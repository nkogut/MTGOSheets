import argparse
import sqlite3
from collections import defaultdict
from contextvars import ContextVar
from pathlib import Path
from string import capwords
from typing import Any

import orjson as json
import xlwings as xw

from mtgo_sheets import util
from mtgo_sheets.config import CONFIG, XlsxFile
from mtgo_sheets.db import get_db_connection
from mtgo_sheets.watchlist_entries import WatchlistEntry
from mtgo_sheets.models import CardDef, CardRow, ExtPriceMap
from mtgo_sheets.tx_logger import TransactionLogger
from mtgo_sheets.wishlist import WishlistHandler

# Context variable to hold the currently processing XlsxFile across function calls
_CURRENT_XLSX: ContextVar[XlsxFile] = ContextVar("current_xlsx")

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

    allow_foils = False # default
    ext_suggestion_data: dict[int, dict[str, Any]] | None = None
    ext_suggestion_ids = None
    if external_suggestions_path is not None:
        # Only consider ids from an xlsx file at this path.
        # A header is required to define each column's contents.
        # An id column is required. All other columns are optional but must map to a column in the entry rows
        allow_foils = True
        if not external_suggestions_path.exists():
            raise FileNotFoundError(f"External suggestions file {external_suggestions_path} does not exist")

        wb = excel_app.books.open(external_suggestions_path)
        ws = wb.sheets[0]
        data = ws.used_range.options(ndim=2).value # ndim=2 forces a 2D list even if there is only 1 row
        if data:
            header = data[0]
            col_names = [
                str(name).strip().lower()
                if name is not None else ""
                for name in header
            ]

            if "id" not in col_names:
                raise ValueError(f"External suggestions xlsx is missing a header row or the 'id' column")
            id_idx = header.index("id")

            ext_suggestion_data = { # {id: {'col 1': val 1}} = {
                int(row[id_idx]): {
                    col_name: value
                    for col_name, value in zip(header, row, strict=True)
                    if col_name and col_name != "id"
                }
                for row in data[1:]
                if row[id_idx] is not None
            }
            ext_suggestion_ids = [str(id_) for id_ in ext_suggestion_data]

    defs = build_suggestions_query(
        conn,
        skip_names=opts["skip_names"],
        modern_only=opts["modern_only"],
        allow_standard=opts["allow_standard"],
        allow_foils=allow_foils,
        ext_suggestion_ids=ext_suggestion_ids
    )

    ids = [d.id for d in defs]
    prices_map = util.get_price_lists(conn, ids)

    for def_entry in defs:
        if (id_ := def_entry.id) not in prices_map:
            continue

        entry = WatchlistEntry(
            vals={
                "id": id_,
                "qty": -1,
                "tag": "auto",
            },
            card_def=def_entry,
            price_hist=prices_map[id_],
            ext_prices=ext_prices,
        )

        # Range allowed for the current price. Given with min/max in either order as '[price1];[price2]'
        if (price_cmd := opts.get("price")):
            prices = [float(price.strip()) for price in price_cmd.split(";")]
            if not (min(prices) <= entry.sell_price and max(prices) >= entry.sell_price):
                continue

        if (age := opts.get("age")) and entry.age < age:
            continue

        if (lowest_max := opts.get("lowest_max")) and entry.price_data["max_6_mo"] < lowest_max:
            # highest price of last  6 months is below target (i.e. card hasn't been valuable enough to care about)
            continue

        if (dist := opts.get("dist_from_min")) and (entry.sell_price / entry.price_data["min"]) > dist:
            # current price is too far from lowest historical price
            # TODO: allow user to specify time range to check in
            continue

        if (targets := opts.get("price_change")) and not satisfies_price_change_targets(entry, targets):
            # price has not changed by the specified relative (pct)/absolute amount
            continue

        entry_dict = entry.to_dict()

        if ext_suggestion_data is None:
            # Only consider the base printing
            # if ext suggestion data is provided, show all variants instead
            if not def_entry.base_printing:
                continue
        else:
            # Add additional information to the entry from the external source
            for col_name, val in ext_suggestion_data[entry.id].items():
                if col_name not in entry_dict:
                    print(f"Warning: column {col_name} from external suggestion source was not present in the original entry. It may not appear in the spreadsheet.")
                entry_dict[col_name] = val

        suggested_rows.append(entry_dict)

    print(f"Found {len(suggested_rows)} cards to suggest")

    return sorted(suggested_rows, key=lambda x: (x["id"] in suggested_last_time, x["name"])) # New on top

def build_suggestions_query(
    conn: sqlite3.Connection,
    skip_names: set[str] | None = None,
    modern_only: bool = True,
    allow_standard: bool = False,
    allow_foils: bool = False,
    ext_suggestion_ids: list[str] | None = None
) -> list[CardDef]:
    """Query the DB for all cards matching the criteria.

    Return a card definition for each id that fulfills all requirements.
    This serves as the first layer of filtering for suggested cards.
    """
    query_params = []
    conditions = []
    skip_names = skip_names or set()
    skip_keywords = {"booster"}
    need_legalities = modern_only or not allow_standard

    if ext_suggestion_ids is not None:
        conditions.append(f"id IN ({', '.join('?' for _ in ext_suggestion_ids)})",)
        query_params.extend(ext_suggestion_ids)

    if not allow_foils:
        conditions.append("foil = FALSE")

    # Skip exact card names
    conditions.append(f"LOWER(name) NOT IN ({', '.join('?' for _ in skip_names)})")
    query_params.extend(name.lower() for name in skip_names)

    # Skip keyword within names
    conditions.extend("LOWER(name) NOT LIKE ?" for _ in skip_keywords)
    query_params.extend(f"%{keyword.lower()}%" for keyword in skip_keywords)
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

def satisfies_price_change_targets(entry: WatchlistEntry, targets: str) -> bool:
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
        value = (new - old) / old if pct else new - old

        if target > 0:
            if value < target:
                return False
        elif value > target:
            return False

    return True

def parse_cards_from_sheet(conn: sqlite3.Connection, ws: xw.Sheet) -> list[CardRow]:
    """Parse card data from each row of the sheet and return a CardRow for each.

    Try to determine ids for cards that don't have one listed.
    """
    file = _CURRENT_XLSX.get()
    last_row = ws.range((ws.cells.last_cell.row, file.cols.index("id") + 1)).end("up").row
    rows = ws.range(
        (file.first_data_row, 1),
        (last_row, len(file.cols)),
    ).value

    if last_row < file.first_data_row:
        return []

    if last_row == file.first_data_row:
        # If there is only 1 row xlwings will return a 1D list. Force rows to always be 2D
        rows = [rows]

    parsed_vals: list[CardRow] = []

    for row_vals in rows:
        vals = {file.cols[col]: row_vals[col] for col in range(len(file.cols))}
        if not vals["name"] and not vals["id"]:
            # Not enough info to identify card
            continue

        # Resolve the id
        if vals.get("id"):
            vals["id"] = int(vals["id"])
        else:
            vals["id"] = util.name_to_id(
                conn,
                vals.get("name", ""),
                vals.get("set", ""),
                vals.get("foil") or False,
            )
        parsed_vals.append(vals)

    return parsed_vals

def create_entries_from_rows(
    conn: sqlite3.Connection,
    card_rows: list[CardRow],
    ext_prices: ExtPriceMap | None = None,
) -> tuple[list[WatchlistEntry], list[CardRow]]:
    """Gather price lists and card definitions for all CardRows and instantiates each as a WatchlistEntry.

    Return a list of all entry objects and a list of all CardRows that could not be converted to WatchlistEntries
    """
    entries: list[WatchlistEntry] = []
    failed_rows: list[CardRow] = []

    ids: list[int] = []
    for row in card_rows:
        if isinstance(id_ := row.get("id"), int):
            ids.append(id_)

    prices_map: dict[int, list[float]] = util.get_price_lists(conn, ids)
    defs_map: dict[int, CardDef] = {}

    if ids:
        for attr in conn.execute(
            f"""
            SELECT id, name, set_, foil, base_printing, variant_data, rarity
            FROM defs
            WHERE id IN ({', '.join('?' for _ in ids)})
            """,
            ids,
        ).fetchall():
            defs_map[attr[0]] = CardDef(
                id=attr[0],
                name=attr[1],
                set_code=attr[2],
                foil=bool(attr[3]),
                base_printing=bool(attr[4]),
                variant_data=json.loads(attr[5]),
                rarity=attr[6] if attr[6] is not None else "",
            )

    for row in card_rows:
        try:
            id_ = row["id"]
            entry = WatchlistEntry(
                vals=row,
                card_def=defs_map[id_],
                price_hist=prices_map[id_],
                ext_prices=ext_prices,
            )
        except Exception as e:
            row["notes"] = (row.get("notes") or "") + f" | failed to process - {e}"
            failed_rows.append(row)
            continue

        entries.append(entry)

    return entries, failed_rows

def process_entries(
    logger: TransactionLogger,
    wishlist_handler: WishlistHandler,
    card_entries: list[WatchlistEntry],
) -> tuple[list[CardRow], list[int], dict[str, list[str]]]:
    """Execute orders for each card.

    Return each card as a row, the ids of previously suggestions (for row sorting purposes), and all alerts
    """
    output_rows: list[CardRow] = []
    suggested_last_time: list[int] = []
    alerts = defaultdict(list)
    for entry in card_entries:
        process_order(entry, logger, wishlist_handler)
        if entry.active:
            output_rows.append(entry.to_dict())
            if entry.hit:
                alerts[entry.hit].append(entry.alert_msg)
        elif entry.qty == -1:
            suggested_last_time.append(entry.id)

    return output_rows, suggested_last_time, alerts

def parse_suggestion_opts_from_sheet(ws: xw.Sheet) -> dict[str, Any]:
    """Initialize the suggestion options field if needed.

    Return the selected suggestion options from the sheet.
    """
    file = _CURRENT_XLSX.get()
    keys = CONFIG.lists.suggestion_option_keys
    num_keys = len(keys)
    opts = dict.fromkeys(keys, None)
    label_cell = ws.cells(file.suggestions_top_row - 1, file.suggestions_left_col)
    if label_cell.value != "Suggestion Args":
        # Create the suggestions box
        label_cell.value = "Suggestion Args"
        for i in range(num_keys):
            ws.cells(file.suggestions_top_row + i, file.suggestions_left_col).value = keys[i]
            ws.cells(file.suggestions_top_row + i, file.suggestions_left_col + 1).value = ""

    # Read args
    opt_range = ws.range(
        (file.suggestions_top_row , file.suggestions_left_col),
        (file.suggestions_top_row + num_keys - 1, file.suggestions_left_col + 1),
    ).value

    for name, val in opt_range:
        if val:
            opts[name] = val

    return opts

def parse_blacklist_from_sheet(ws: xw.Sheet) -> list[str]:
    """Initialize the blacklist input field if needed.

    Return the list of cards typed by the user in the blacklist entry cell
    """
    file = _CURRENT_XLSX.get()
    label_cell = ws.cells(file.blacklist_row, file.blacklist_col - 1)
    blacklist_cell = ws.cells(file.blacklist_row, file.blacklist_col)
    if not label_cell.value:
        label_cell.value = "Blacklist (; sep)"

    blacklist = blacklist_cell.value # User-typed cards
    blacklist_cell.value = ""

    if blacklist is None:
        return []

    return [card.strip() for card in blacklist.split(";")]

def update_blacklist(ws: xw.Sheet, card_rows: list[CardRow]) -> tuple[list[str], list[CardRow]]:
    """Update the saved blacklist with any new cards from the sheet.

    Return all blacklisted card names and all card rows that are unaffected by the blacklist.
    """
    file = _CURRENT_XLSX.get()
    path = file.suggestion_card_blacklist
    if not path:
        return [], card_rows
    remaining_rows = []
    blacklist = parse_blacklist_from_sheet(ws)
    for row in card_rows:
        if row["add_to_blacklist"]:
            blacklist.append(row["name"])
        else:
            remaining_rows.append(row)

    blacklist = [new_name.strip() for new_name in blacklist]
    if path.exists():
        existing_blacklist = json.loads(path.read_bytes())
        blacklist.extend(existing_blacklist)
    path.write_bytes(json.dumps(blacklist))
    return blacklist, remaining_rows

def write_back_card_rows(ws: xw.Sheet, wb: xw.Book, output_rows: list[CardRow]) -> None:
    """Update spreadsheet with the new card rows."""
    file = _CURRENT_XLSX.get()
    last_row = ws.range((ws.cells.last_cell.row, file.cols.index("id") + 1)).end("up").row
    if last_row >= file.first_data_row:
        ws.range(
            (file.first_data_row, 1),
            (last_row, len(file.cols)),
        ).clear_contents()

    output = [[row.get(col, "") for col in file.cols] for row in output_rows]
    ws.range((file.first_data_row, 1)).value = output
    ws.cells(1, 2).value = f"Last updated: {CONFIG.today}"

    # Verify that the file actually saved (i.e. no other process locked the spreadsheet)
    old_mod_time = file.path.stat().st_mtime
    wb.save()
    if file.path.stat().st_mtime == old_mod_time:
        raise OSError("Unable to save the Excel file. Make sure that it is not opened in another process")

    print(f"Successfully updated {file.path}\n")

def update_xlsx(file: XlsxFile) -> None:
    """Update all data in the tracker spreadsheet using today's prices."""
    token = _CURRENT_XLSX.set(file)
    try:
        print(f"=== Updating {file.path} ===")

        updated_successfully = True
        excel_app = xw.App(visible=False)
        wishlist_handler = WishlistHandler(file.wishlist_dir)

        if not file.path.exists():
            temp_book = xw.Book()
            temp_book.sheets[0].range((file.first_data_row - 1, 1)).value = [file.cols]
            temp_book.save(file.path)
            temp_book.close()

        util.assert_editable(file.path)
        wb = excel_app.books.open(file.path)
        ws = wb.sheets[0]

        if CONFIG.paths.external_prices.exists():
            ext_prices = json.loads(CONFIG.paths.external_prices.read_bytes())
        else:
            ext_prices = None

        try:
            with (
                TransactionLogger(file.log_path, file.log_cols, excel_app) as logger,
                get_db_connection() as conn,
            ):
                card_rows = parse_cards_from_sheet(conn, ws)
                blacklist, remaining_rows = update_blacklist(ws, card_rows)
                card_entries, failed_rows = create_entries_from_rows(conn, remaining_rows, ext_prices)
                output_rows, suggested_last_time, alerts = process_entries(logger, wishlist_handler, card_entries)

                suggestion_opts = parse_suggestion_opts_from_sheet(ws)
                if suggestion_opts.get("enabled"):
                    suggestion_opts["skip_names"] = {row["name"] for row in output_rows}.union(blacklist)
                    suggested_rows = get_suggested_cards(
                        conn,
                        excel_app,
                        suggestion_opts,
                        suggested_last_time,
                        file.external_suggestions_path,
                        ext_prices=ext_prices,
                    )
                else:
                    suggested_rows = []

            if file.sort_fn is not None:
                output_rows = sorted(output_rows, key=file.sort_fn)
            all_card_rows = output_rows + suggested_rows + failed_rows

            write_back_card_rows(ws, wb, all_card_rows)
            display_alerts(alerts)

        except Exception as e:
            print(f"Error occurred while updating {file.path}: {e}")
            updated_successfully = False
        finally:
            if updated_successfully:
                wishlist_handler.flush()
                ws.cells(1, 2).color = None
            else:
                ws.cells(1, 2).color = (255, 0, 0) # Red to indicate an update failure
            wb.close()

            excel_app.quit()
    finally:
        _CURRENT_XLSX.reset(token)

def process_order(
        entry: WatchlistEntry,
        logger: TransactionLogger,
        wishlist_handler: WishlistHandler,
    ) -> None:
    """Update the entry, spreadsheet, log, and wishlist based on the result of the order command."""
    if not (order_cmd := entry.pending_order):
        return

    action, qty, prices = parse_order(order_cmd)
    if action == "a": # arbitrage
        logger.add_transaction(entry.arbitrage(qty, prices))

    elif action == "b": # buy - b[qty];<price>
        buy_price = prices[0] if len(prices) > 0 else None
        transaction = entry.buy(qty, buy_price)
        logger.add_transaction(transaction)
        wishlist_handler.add_to_wishlist(entry.id, "buy", entry.buy_from, entry.qty)

    elif action == "s": # sell - s[qty];<price>
        sell_price = prices[0] if len(prices) > 0 else None
        transaction = entry.sell(qty, sell_price)
        logger.add_transaction(transaction)
        wishlist_handler.add_to_wishlist(entry.id, "sell", entry.sell_to, qty)

    elif action == "r": # revise
        old = logger.get_last_transaction(entry.id)
        if old is None:
            raise ValueError(f"Unable to undo a past transaction for {entry.name}")
        logger.add_transaction(entry.revise(qty, prices, old))
    else:
        raise ValueError(f"Unknown action {action} for {entry.name} with order {order_cmd}")

def parse_order(order_cmd: str) -> tuple[str, int, list[float]]:
    """Parse the components of an order like 'a2;0.5;0.6'."""
    action = order_cmd[0].lower()
    args = [float(arg.strip()) for arg in order_cmd[1:].split(";")]
    qty = int(args[0])
    prices = args[1:]
    return action, qty, prices

def display_alerts(alerts: dict[str, list[str]]) -> None:
    """Print a summary of all alerts triggered while processing the spreadsheet."""
    if alerts:
        print("======== Alerts ========")
        alert_order = {"Arb": 0, "Sell": 1, "Buy": 2}

        for type_, msgs in sorted(alerts.items(), key=lambda kv: alert_order.get(kv[0], float("inf"))):
            print("-" * 10)
            print(capwords(type_))
            for msg in msgs:
                print(f"- {msg}")
        print("=" * 24)

def print_file_names() -> None:
    """Prints all available xlsx files in config.toml."""
    print("Available files:")
    for key in CONFIG.xlsx.keys():
        print(f"  - {key}")

def print_file_params(file_name) -> None:
    """Prints all settings in config.toml for a given file."""
    if (file := CONFIG.xlsx.get(file_name)) is None:
        print(f"Error: '{file_name}' not found in config.toml.\n")
        print_file_names()
        return

    print(f"Parameters for '{file_name}':")
    for key, value in vars(file).items():
        print(f"  {key}: {value}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser()

    parser.add_argument(
        "-f", "--file",
        help="Update only the specified file name (from config.toml)",
    )

    parser.add_argument(
        "-i", "--info",
        help="Print all settings for a specified file name",
    )

    parser.add_argument(
        "-l", "--list",
        action="store_true",
        help="List all available xlsx files",
    )

    parser.add_argument(
        "--debug",
        action="store_true",
        help="Only touch the debug spreadsheet and log",
    )

    args = parser.parse_args()

    if args.debug:
        update_xlsx(CONFIG.xlsx["debug"])

    elif args.file:
        if args.file in CONFIG.xlsx:
            update_xlsx(CONFIG.xlsx[args.file])
        else:
            print(f"Error: '{args.file}' not found in config.toml")
            print_file_names()

    elif args.list:
        print_file_names()

    elif args.info:
        print_file_params(args.info)

    else:
        # Update all sheets
        for file in CONFIG.xlsx.values():
            if file.auto_update:
                update_xlsx(file)
