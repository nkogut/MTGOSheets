import argparse
import sqlite3
from collections import defaultdict
from string import capwords

import orjson as json
import xlwings as xw

from mtgo_sheets import util
from mtgo_sheets.config import CONFIG, XlsxFile
from mtgo_sheets.db import get_db_connection
from mtgo_sheets.models import CardDef, CardRow, ExtPriceMap
from mtgo_sheets.suggestions import get_suggested_cards
from mtgo_sheets.tracker_workbook import TrackerWorkbook
from mtgo_sheets.tx_logger import TransactionLogger
from mtgo_sheets.watchlist_entries import WatchlistEntry
from mtgo_sheets.wishlist import WishlistHandler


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

def update_blacklist(workbook: TrackerWorkbook, card_rows: list[CardRow]) -> tuple[list[str], list[CardRow]]:
    """Update the saved blacklist with any new cards from the sheet.

    Return all blacklisted card names and all card rows that are unaffected by the blacklist.
    """
    path = workbook.cfg.suggestion_card_blacklist
    if not path:
        return [], card_rows
    remaining_rows = []
    blacklist = workbook.parse_blacklist_from_sheet()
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

def write_back_card_rows(ws: xw.Sheet, wb: xw.Book, xlsx_cfg: XlsxFile, output_rows: list[CardRow]) -> None:
    """Update spreadsheet with the new card rows."""
    last_row = ws.range((ws.cells.last_cell.row, xlsx_cfg.cols.index("id") + 1)).end("up").row
    if last_row >= xlsx_cfg.first_data_row:
        ws.range(
            (xlsx_cfg.first_data_row, 1),
            (last_row, len(xlsx_cfg.cols)),
        ).clear_contents()

    output = [[row.get(col, "") for col in xlsx_cfg.cols] for row in output_rows]
    ws.range((xlsx_cfg.first_data_row, 1)).value = output
    ws.cells(xlsx_cfg.status_row, xlsx_cfg.status_col).value = f"Last updated: {CONFIG.today}"

    # Verify that the file actually saved (i.e. no other process locked the spreadsheet)
    old_mod_time = xlsx_cfg.path.stat().st_mtime
    wb.save()
    if xlsx_cfg.path.stat().st_mtime == old_mod_time:
        raise OSError("Unable to save the Excel file. Make sure that it is not opened in another process")

    print(f"Successfully updated {xlsx_cfg.path}\n")

def update_xlsx(xlsx_cfg: XlsxFile) -> None:
    """Update all data in the tracker spreadsheet using today's prices."""
    print(f"=== Updating {xlsx_cfg.path} ===")

    excel_app = xw.App(visible=False)
    wishlist_handler = WishlistHandler(xlsx_cfg.wishlist_dir)
    ext_path = CONFIG.paths.external_prices
    ext_prices = json.loads(ext_path.read_bytes()) if ext_path.exists() else None

    try:
        with (
            TrackerWorkbook(xlsx_cfg, excel_app) as sheet,
            TransactionLogger(xlsx_cfg.log_path, xlsx_cfg.log_cols, excel_app) as logger,
            get_db_connection() as conn,
        ):
            card_rows = sheet.parse_cards_from_sheet(conn)
            blacklist, remaining_rows = update_blacklist(sheet, card_rows)
            card_entries, failed_rows = create_entries_from_rows(conn, remaining_rows, ext_prices)
            output_rows, suggested_last_time, alerts = process_entries(logger, wishlist_handler, card_entries)

            suggestion_opts = sheet.parse_suggestion_opts_from_sheet()
            if suggestion_opts.get("enabled"):
                suggestion_opts["skip_names"] = {row["name"] for row in output_rows}.union(blacklist)
                suggested_rows = get_suggested_cards(
                    conn,
                    excel_app,
                    suggestion_opts,
                    suggested_last_time,
                    xlsx_cfg.external_suggestions_path,
                    ext_prices=ext_prices,
                )
            else:
                suggested_rows = []
            print(f"Found {len(suggested_rows)} cards to suggest")

            if xlsx_cfg.sort_fn is not None:
                output_rows = sorted(output_rows, key=xlsx_cfg.sort_fn)
            all_card_rows = output_rows + suggested_rows + failed_rows

            sheet.write_back_card_rows(all_card_rows)
            display_alerts(alerts)
            wishlist_handler.flush()
    except Exception as e:
        print(f"Error occurred while updating {xlsx_cfg.path}: {e}")
    finally:
        excel_app.quit()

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
    """Print all available xlsx files in config.toml."""
    print("Available files:")
    for key in CONFIG.xlsx:
        print(f"  - {key}")

def print_file_params(file_name: str) -> None:
    """Print all settings in config.toml for a given file."""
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
