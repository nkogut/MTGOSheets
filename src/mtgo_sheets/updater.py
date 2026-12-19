import gzip
import sqlite3
import tempfile
from collections import defaultdict
from datetime import date, datetime, timedelta
from io import BytesIO
from pathlib import Path
from typing import Any
from zipfile import ZipFile

import orjson as json
import requests

from mtgo_sheets.config import CONFIG, XlsxFile
from mtgo_sheets.constants import RETRO_FRAMES, TREATMENTS
from mtgo_sheets.db import get_db_connection
from mtgo_sheets.models import CardDef
from mtgo_sheets.util import clean_collector_no
from mtgo_sheets.wishlist import dump_ids

GOAT_PRICES_URL = "https://www.goatbots.com/download/prices"
GOAT_DEFS_URL = f"{GOAT_PRICES_URL}/card-definitions.zip"
GOAT_PRICE_TODAY_URL = f"{GOAT_PRICES_URL}/price-history.zip"
SCRYFALL_BULK_URL = "https://api.scryfall.com/bulk-data"
SCRYFALL_SETS_URL = "https://api.scryfall.com/sets"
STANDARD_LEGALITY_URL = "https://whatsinstandard.com/api/v6/standard.json"

SCRYFALL_HEADERS = {
    "User-Agent": "MTGSetLegalityApp/1.0",
    "Accept": "*/*",
}

# Set-filtering
MODERN_ALLOWED_SET_TYPES = ("core", "expansion", "draft_innovation")
MODERN_SET_NAME_BLACKLIST = ("commander",)
UNKNOWN_COLLECTOR_SORT_KEY = 9_999_999

def extract_variant_data(card: dict[str, Any] | None, is_foil: bool) -> dict[str, str]:
    """Parse a Scryfall card entry to determine printing details."""
    if not card:
        return {
            "collector_num": "",
            "treatment": "normal",
            "frame": "regular",
            "finish": "normal",
        }

    effects = set(card.get("frame_effects") or []) | set(card.get("promo_types") or [])
    finishes = set(card.get("finishes") or [])

    treatment = next(
        (t for t in TREATMENTS if t in effects),
        "borderless" if card.get("border_color") == "borderless" else "normal",
    )

    is_retro = card.get("frame") in RETRO_FRAMES or "retro" in effects
    is_etched = is_foil and ("etched" in finishes or "etched" in effects)

    return {
        "collector_num": clean_collector_no(str(card.get("collector_number") or "")),
        "treatment": treatment,
        "frame": "retro" if is_retro else "regular",
        "finish": "etched" if is_etched else "normal",
    }


def collector_sort_key(card_def: CardDef) -> int:
    """Get the integer value of a collector number. Used as a sorting key."""
    raw = card_def.variant_data.get("collector_num", "")
    digits = "".join(filter(str.isdigit, str(raw)))
    return int(digits) if digits else UNKNOWN_COLLECTOR_SORT_KEY

def fetch_defs_data(conn: sqlite3.Connection) -> list[CardDef]:
    """Download and parse card definitions. Return a CardDef for every new ID available."""
    # Get limited info for each card in goatbots' dataset
    re_defs = requests.get(GOAT_DEFS_URL)
    re_defs.raise_for_status()

    with tempfile.TemporaryDirectory() as temp_dir:
        zip_dir = Path(temp_dir)
        with ZipFile(BytesIO(re_defs.content)) as zip_file:
            zip_file.extractall(zip_dir)

        defs_path = zip_dir / "card-definitions.txt"
        all_defs = json.loads(defs_path.read_bytes())

    # Only process mtgo_ids that do not already exist in the database
    existing_ids = {row[0] for row in conn.execute("SELECT id FROM defs").fetchall()}
    new_defs = {int(k): v for k, v in all_defs.items() if int(k) not in existing_ids}
    if not new_defs:
        return []

    # Get frame/printing/treatment details from Scryfall for the new defs
    # Get the most recent download from the catalogue
    re_catalogue = requests.get(SCRYFALL_BULK_URL, headers=SCRYFALL_HEADERS)
    re_catalogue.raise_for_status()
    default_cards_url = next(
        d["jsonl_download_uri"]
        for d in re_catalogue.json()["data"] if d["type"] == "default_cards"
    )
    re_printings = requests.get(default_cards_url, stream=True)
    re_printings.raise_for_status()

    scryfall_by_id = {}
    scryfall_by_name_set = defaultdict(list)

    # Gather relevant mtgo_ids
    with gzip.GzipFile(fileobj=re_printings.raw) as f:
        for line in f:
            card = json.loads(line)
            if (mtgo_id := card.get("mtgo_id")) is not None:
                scryfall_by_id[mtgo_id] = card
            if (foil_id := card.get("mtgo_foil_id")) is not None:
                scryfall_by_id[foil_id] = card

            name = card.get("name", "").lower().strip()
            set_ = card.get("set", "").lower().strip()
            scryfall_by_name_set[(name, set_)].append(card)

    card_defs_list = []

    # Map Scryfall data to the new defs
    for id_, attrs in new_defs.items():
        card = scryfall_by_id.get(id_)
        is_foil = bool(attrs["foil"])

        # Scryfall does not have mtgo_foil_id for all new cards.
        # Try to infer id based on the non-foil version if needed
        if not card and is_foil:
            card = find_foil_without_scryfall_id(attrs, scryfall_by_name_set)

        variant_data = extract_variant_data(card, is_foil=is_foil)
        if not variant_data["collector_num"]:
            variant_data["collector_num"] = clean_collector_no(str(attrs["version"] or ""))

        card_defs_list.append(
            CardDef(
                id=id_,
                name=attrs["name"],
                set_code=attrs["cardset"],
                foil=is_foil,
                base_printing=False,
                variant_data=variant_data,
                rarity=attrs["rarity"] or "",
            )
        )

    # Determine which card is the base printing
    groups = defaultdict(list)
    for def_ in card_defs_list:
        groups[(def_.name, def_.set_code, def_.foil)].append(def_)

    for group in groups.values():
        normals = [
            c for c in group
            if c.variant_data.get("treatment") == "normal"
            and c.variant_data.get("frame") == "regular"
        ]
        candidates = normals if normals else group
        candidates.sort(key=collector_sort_key)

        candidates[0].base_printing = True

    return card_defs_list

def update_defs_from_zip(conn: sqlite3.Connection, defs: list[CardDef]) -> None:
    """Initialize the definitions of new card printings."""
    conn.executemany(
        """
        INSERT INTO defs (id, name, set_, foil, base_printing, variant_data, rarity)
        VALUES (:id, :name, :set_code, :foil, :base_printing, :variant_data_json, :rarity)
        ON CONFLICT(id) DO NOTHING
        """,
        [
            {
                **card.model_dump(),
                "variant_data_json": json.dumps(card.variant_data).decode("utf-8")
            }
            for card in defs
        ],
    )

def update_legal_sets() -> None:
    """Get up-to-date set legality for each format."""
    set_legalities = {
        "modern": get_modern_sets(),
        "standard": get_standard_sets(),
    }

    CONFIG.paths.set_legalities.write_bytes(json.dumps(set_legalities))

def get_modern_sets() -> list[str]:
    """Return all modern legal set codes."""
    modern_legality_req = SCRYFALL_SETS_URL
    res = requests.get(modern_legality_req, headers=SCRYFALL_HEADERS)
    res.raise_for_status()
    modern_data = res.json()["data"]

    sets = [
        s for s in modern_data if "mtgo_code" in s and
        s["set_type"] in MODERN_ALLOWED_SET_TYPES
    ]
    release_8ed = next(s["released_at"] for s in sets if s["mtgo_code"] == "8ed")
    return [
        s["mtgo_code"] for s in sets
        if s["released_at"] >= release_8ed and
        all(name not in s["name"].lower() for name in MODERN_SET_NAME_BLACKLIST)
    ]

def get_standard_sets() -> list[str]:
    """Return all standard legal set codes."""
    res = requests.get(STANDARD_LEGALITY_URL)
    res.raise_for_status()

    standard_data = res.json()["sets"]
    return [
        s["code"].lower() for s in standard_data if
        s["code"] is not None and (
        s["exitDate"]["exact"] is None or
        datetime.strptime(s["exitDate"]["exact"], '%Y-%m-%dT%H:%M:%S.%f').date() > CONFIG.today)
    ]

def get_price_history_url(year: int | None) -> str:
    """Return the year-long goatbots price history zip url for the year (if provided) or the url for just today."""
    if year is None:
        return GOAT_PRICE_TODAY_URL
    if year < CONFIG.start_date.year:
        raise ValueError(f"Year must be >= {CONFIG.start_date.year}")

    return f"{GOAT_PRICES_URL}/price-history-{year}.zip"

def fetch_missing_price_history(year: int | None) -> None:
    """Update price lists for all dates since the last update."""
    print("Missing older prices. Retrieving them first.")

    if year is not None:
        # Go back one year first, then retry current year
        update_prices(year - 1)
        update_prices(year)
    else:
        # Get all prices up to today's, then get today's
        update_prices(CONFIG.today.year)
        update_prices()

def update_db_with_prices(conn: sqlite3.Connection, new_prices: dict[int, list[float]], total_days: int) -> None:
    """Update all ids in the database with the prices from this update."""
    if not new_prices:
        return

    all_prices = {}
    price_entries = conn.execute("SELECT id, price_list FROM prices").fetchall()
    existing_prices = {id_: json.loads(price_list) for id_, price_list in price_entries}

    for id_, new in new_prices.items():
        old = existing_prices.get(id_, [])
        padding = [0] * (total_days - len(old) - len(new))
        all_prices[id_] = old + padding + new

    with conn:
        conn.executemany(
            """
            INSERT INTO prices (id, price_list)
            VALUES (?, ?)
            ON CONFLICT(id) DO UPDATE
            SET price_list = excluded.price_list
            """,
            [(id_, json.dumps(prices)) for id_, prices in all_prices.items()],
        )

def update_card_definitions() -> None:
    """Update definitions for all new cards."""
    with get_db_connection() as conn:
        if (defs_to_insert:= fetch_defs_data(conn)):
            update_defs_from_zip(conn, defs_to_insert)

def update_prices(year: int | None = None) -> None:
    """Get all price updates since the last update and append them to each id's price history."""
    # Get the number of dates already in the database by selecting an arbitrary price list
    with get_db_connection() as conn:
        price_list = conn.execute("SELECT price_list FROM prices LIMIT 1").fetchone()

    days_recorded = len(json.loads(price_list[0])) if price_list is not None else 0
    update_card_definitions()

    next_date = CONFIG.start_date + timedelta(days=days_recorded + 1)

    # The most recent price sheet is always 1 day behind today
    if next_date >= CONFIG.today:
        print("All dates have already been added")
        return

    # Download and process missing days
    url = get_price_history_url(year)
    print(f"Getting newest prices from {url}")
    res = requests.get(url)
    res.raise_for_status()

    new_prices = defaultdict(list)
    with tempfile.TemporaryDirectory() as temp_dir:
        zip_dir = Path(temp_dir)
        with ZipFile(BytesIO(res.content)) as zip_file:
            zip_file.extractall(zip_dir)

        file_paths = sorted(zip_dir.iterdir(), key=lambda p: p.name)

        for file_path in file_paths:
            file_date = date.fromisoformat(file_path.stem.removeprefix("price-history-"))

            if (file_date > next_date):
                fetch_missing_price_history(year)
                return

            if file_date < next_date:
                continue

            print(f"Getting prices from {file_path.name}")
            next_date += timedelta(days=1)
            days_recorded += 1

            contents = json.loads(file_path.read_bytes())
            for key, price in contents.items():
                new_prices[int(key)].append(price)

    with get_db_connection() as conn:
        update_db_with_prices(conn, new_prices, days_recorded)

    print(f"Successfully updated db with {url}")

def update_external(id_sources: list[XlsxFile]) -> None:
    """Save live prices from external sources."""
    try:
        import mtgo_sheets.external_price_updater as ext_updater  # noqa: PLC0415
    except ImportError as e:
        raise NotImplementedError(
            "External price updating is disabled in the public release. "
            "Implement mtgo_sheets.external_price_updater.update_external_prices()."
        ) from e

    ext_wishlist_path = dump_ids(id_sources)
    try:
        ext_prices = ext_updater.update_external_prices(str(ext_wishlist_path))

        CONFIG.paths.external_prices.write_bytes(json.dumps(ext_prices))

        hist_path = CONFIG.paths.external_prices_hist
        try:
            ext_prices_hist = json.loads(hist_path.read_bytes())
        except FileNotFoundError:
            ext_prices_hist = {}

        # Only storing the final snapshot taken per day
        ext_prices_hist[CONFIG.today.strftime("%Y-%m-%d")] = ext_prices
        hist_path.write_bytes(json.dumps(ext_prices_hist))

    except Exception as e:
        print(f"\n\nWARNING: Failed to update external prices.\nExternal prices may be stale.\n{e}\n\n")

def find_foil_without_scryfall_id(
    attrs: dict,
    scryfall_by_name_set: dict[tuple[str, str], list[dict]],
) -> dict | None:
    """Match a foil card with a missing mtgo_foil_id using its collector number. Fall back to name/set match."""
    key = (attrs["name"].lower().strip(), attrs["cardset"].lower().strip())
    matches = scryfall_by_name_set.get(key, [])
    collector_no = clean_collector_no(attrs["version"] or "")

    if collector_no:
        for match in matches:
            if clean_collector_no(str(match.get("collector_number", ""))) == collector_no:
                return match

    return matches[0] if matches else None


if __name__ == "__main__":
    update_prices()
    update_legal_sets()

    files = [file for file in CONFIG.xlsx.values()  if not file.ignore_for_ext_prices]
    update_external(files)
