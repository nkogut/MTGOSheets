import sqlite3
from pathlib import Path
from typing import Any

import orjson as json
import xlwings as xw

from mtgo_sheets import util
from mtgo_sheets.config import CONFIG
from mtgo_sheets.models import CardDef, CardRow, ExtPriceMap
from mtgo_sheets.watchlist_entries import WatchlistEntry


def get_suggested_cards(
    conn: sqlite3.Connection,
    excel_app: xw.main.App,
    opts: dict[str, Any],
    suggested_last_time: list[int],
    external_suggestions_path: Path | None = None,
    ext_prices: ExtPriceMap | None = None,
) -> list[CardRow]:
    """Apply filters from user defined opts and return all matching cards."""
    suggested_rows = []
    ext_suggestion_data: dict[int, dict[str, Any]] | None = None
    ext_suggestion_ids: list[str] | None = None

    if external_suggestions_path is not None:
        ext_suggestion_data = _load_ext_suggestions(excel_app, external_suggestions_path)
        if ext_suggestion_data is not None:
            ext_suggestion_ids = [str(id_) for id_ in ext_suggestion_data]

    defs = _build_suggestions_query(
        conn,
        skip_names=opts["skip_names"],
        modern_only=bool(opts["modern_only"]),
        allow_standard=bool(opts["allow_standard"]),
        allow_foils=bool(opts.get("allow_foils")),
        allow_variants=bool(opts.get("allow_variants")),
        ext_suggestion_ids=ext_suggestion_ids
    )

    ids = [d.id for d in defs]
    prices_map = util.get_price_lists(conn, ids)

    for def_entry in defs:
        if (id_ := def_entry.id) not in prices_map:
            continue

        entry = WatchlistEntry(
            vals={"id": id_, "qty": -1, "tag": "auto"},
            card_def=def_entry,
            price_hist=prices_map[id_],
            ext_prices=ext_prices,
        )

        if not _passes_opt_filters(entry, opts):
            continue

        entry_dict = entry.to_dict()

        if ext_suggestion_data is not None:
            # Add additional information to the entry from the external source
            for col_name, val in ext_suggestion_data[entry.id].items():
                if col_name not in entry_dict:
                    print(f"Warning: column {col_name} from external suggestion source was not present.")
                entry_dict[col_name] = val

        suggested_rows.append(entry_dict)

    # Order new suggestions to the top
    return sorted(suggested_rows, key=lambda x: (x["id"] in suggested_last_time, x["name"]))

def _build_suggestions_query(
    conn: sqlite3.Connection,
    skip_names: set[str] | None = None,
    modern_only: bool = True,
    allow_standard: bool = False,
    allow_foils: bool = False,
    allow_variants: bool = False,
    ext_suggestion_ids: list[str] | None = None
) -> list[CardDef]:
    """Query the DB for all cards matching the criteria.

    Return a card definition for each id that fulfills all requirements.
    This serves as the first layer of filtering for suggested cards.
    """
    query_params = []
    conditions = []
    skip_names = skip_names or set()
    need_legalities = modern_only or not allow_standard

    if ext_suggestion_ids is not None:
        conditions.append(f"id IN ({', '.join('?' for _ in ext_suggestion_ids)})")
        query_params.extend(ext_suggestion_ids)

    if not allow_foils:
        conditions.append("foil = FALSE")

    if not allow_variants:
        conditions.append("base_printing = TRUE")

    # Skip exact card names
    if skip_names:
        conditions.append(f"LOWER(name) NOT IN ({', '.join('?' for _ in skip_names)})")
        query_params.extend(name.lower() for name in skip_names)

    # Skip keyword within names
    conditions.extend("LOWER(name) NOT LIKE ?" for _ in CONFIG.lists.suggestion_keyword_blacklist)
    query_params.extend(f"%{keyword.lower()}%" for keyword in CONFIG.lists.suggestion_keyword_blacklist)
    blacklisted_sets: list[str] = CONFIG.lists.suggestion_set_blacklist.copy()

    if need_legalities:
        try:
            set_legalities = json.loads(CONFIG.paths.set_legalities.read_bytes())
        except (FileNotFoundError, json.JSONDecodeError) as e:
            print(f"Warning: failed to update set legalities: {e}")
            set_legalities = {}

        if modern_only:
            modern_sets = set_legalities.get("modern", [])
            if not modern_sets:
                print("Warning: failed to update modern legal sets")

            conditions.append(f"LOWER(set_) IN ({', '.join('?' for _ in modern_sets)})")
            query_params.extend(modern_sets)

        if not allow_standard:
            standard_sets = set_legalities.get("standard", [])
            if not standard_sets:
                print("Warning: failed to update standard legal sets")
            blacklisted_sets.extend(standard_sets)

    if blacklisted_sets:
        conditions.append(f"LOWER(set_) NOT IN ({', '.join('?' for _ in blacklisted_sets)})")
        query_params.extend(blacklisted_sets)

    query = "SELECT id, name, set_, foil, base_printing, variant_data, rarity FROM defs"
    if conditions:
        query += " WHERE " + "\nAND ".join(conditions)

    rows = conn.execute(query, query_params).fetchall()
    return [
        CardDef(
            id=row[0],
            name=row[1],
            set_code=row[2],
            foil=bool(row[3]),
            base_printing=bool(row[4]),
            variant_data=json.loads(row[5]),
            rarity=row[6] if row[6] is not None else "",
        )
        for row in rows
    ]

def _load_ext_suggestions(
    excel_app: xw.main.App,
    external_suggestions_path: Path,
) -> dict[int, dict[str, Any]] | None:
    """Load external suggestion rows from an xlsx file. A header with an id column is required."""
    ext_suggestion_data: dict[int, dict[str, Any]] | None = None
    if not external_suggestions_path.exists():
        raise FileNotFoundError(f"External suggestions file {external_suggestions_path} does not exist")

    wb = excel_app.books.open(external_suggestions_path)
    try:
        ws = wb.sheets[0]
        data = ws.used_range.options(ndim=2).value # ndim=2 forces a 2D list even if there is only 1 row
    finally:
        wb.close()
    if data:
        header = data[0]
        col_names = [
            str(name).strip().lower()
            if name is not None else ""
            for name in header
        ]

        if "id" not in col_names:
            raise ValueError("External suggestions xlsx is missing a header row or the 'id' column")
        id_idx = col_names.index("id")

        ext_suggestion_data = {
            int(row[id_idx]): {
                col_name: value
                for col_name, value in zip(header, row, strict=True)
                if col_name and col_name != "id"
            }
            for row in data[1:]
            if row[id_idx] is not None
        }

    return ext_suggestion_data

def _passes_opt_filters(entry: WatchlistEntry, opts: dict[str, Any]) -> bool:
    """Return True if the entry satisfies all filter options defined by the on-sheet config options."""
    # Range allowed for the current price. Given with min/max in either order as '[price1];[price2]'
    if (price_cmd := opts.get("price")):
        prices = [float(price.strip()) for price in price_cmd.split(";")]
        if not (min(prices) <= entry.sell_price and max(prices) >= entry.sell_price):
            return False

    # Reject if printed more recently than the specified age
    if (age := opts.get("age")) and entry.age < age:
        return False

    # Reject if 6-month high is below target
    if (lowest_max := opts.get("lowest_max")) and entry.price_data["max_6_mo"] < lowest_max:
        return False

    # Reject if current price is too far above its historical min
    if (dist := opts.get("dist_from_min")) and (entry.sell_price / entry.price_data["min"]) > dist:
        return False

    # Reject if one or more specified relative/absolute price change targets are not met
    if targets := opts.get("price_change"):
        return _satisfies_price_change_targets(entry, targets)

    return True

def _satisfies_price_change_targets(entry: WatchlistEntry, targets: str) -> bool:
    """Return True if the card meets all price change targets.

    Targets are supplied by the user as suggestion options like:
        '[days ago 1];[target change since then 1]<%> | [days ago 2];[target change since then 2]<%> | ...'
    """
    for raw_cmd in (cmd.strip() for cmd in targets.split("|")):
        pct = "%" in raw_cmd
        cmd = raw_cmd.rstrip("%").strip()

        days_ago_str, target_str = cmd.split(";")
        days_ago = int(days_ago_str) + 1
        target = float(target_str)
        if pct:
            target /= 100

        if days_ago > entry.age:
            continue

        old = entry.price_hist[-days_ago]
        new = entry.price_hist[-1]
        if pct and old == 0:
            continue # Prevent division by zero
        value = (new - old) / old if pct else new - old

        if target > 0:
            if value < target:
                return False
        elif value > target:
            return False

    return True
