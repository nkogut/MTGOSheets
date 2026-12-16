from collections import defaultdict
from pathlib import Path

import xlwings as xw

from mtgo_sheets.config import CONFIG, XlsxFile


class WishlistHandler:
    """Track wishlist additions throughout card entry processing.

    Save all updates to the correct wishlist files for each XlsxFile preference, vendor, and action when done.
    """

    def __init__(self, base_dir: Path | None = None) -> None:
        self.base_dir = base_dir
        self.wishlists: dict[Path, list[tuple[int, int]]] = defaultdict(list)

    def add_to_wishlist_path(self, id_: int, qty: int, path: Path | str) -> None:
        """Store data for one wishlist line along with the path it will be written to on flush."""
        self.wishlists[Path(path)].append((id_, qty))

    def add_to_wishlist(
        self,
        id_: int,
        action: str,
        vendor: str | None = None,
        qty: int = 1,
        base_dir: Path | None = None
    ) -> None:
        """Determine a wishlist path based on the wishlist directory, action, and vendor.

        Queue the entry for writing when the wishlist is flushed.
        """
        target_dir = base_dir or self.base_dir
        if target_dir is None:
            raise ValueError("No base_dir provided for add_to_wishlist.")

        if vendor is not None:
            path = target_dir / f"wishlist_{CONFIG.today}_{action}_{vendor}.dek"
        else:
            path = target_dir / f"wishlist_{CONFIG.today}_{action}.dek"

        self.add_to_wishlist_path(id_, qty, path)

    def flush(self) -> list[Path]:
        """Flush all wishlists to disk. Return all wishlists that were created/modified this way."""
        modified_files = []
        for path, entries in self.wishlists.items():
            if not path.exists():
                path.parent.mkdir(parents=True, exist_ok=True)
                contents = (
                    '<?xml version="1.0" encoding="utf-8"?>\n'
                    '<Deck xmlns:xsd="http://www.w3.org/2001/XMLSchema" '
                    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
                    '  <NetDeckID>0</NetDeckID>\n'
                    '  <PreconstructedDeckID>0</PreconstructedDeckID>\n'
                )
            else:
                contents = path.read_text(encoding="utf-8").replace("</Deck>", "")

            for id_, qty in entries:
                contents += f'  <Cards CatID="{id_:.0f}" Quantity="{qty:.0f}"/>\n'

            contents += "</Deck>"

            path.write_text(contents, encoding="utf-8")
            print(f"Updated {path.name} with {len(entries)} cards")
            modified_files.append(path)

        self.wishlists.clear()
        return modified_files


def dump_ids(files: list[XlsxFile]) -> Path:
    """Open all xlsx files and generate a wishlist containing their tracked cards.

    Return a path to the wishlist file.
    """
    excel_app = None
    wishlist_handler = WishlistHandler()

    try:
        excel_app = xw.App(visible=False)
        for file in files:
            wb = excel_app.books.open(file.path)
            ws = wb.sheets[0]
            last_row = ws.range((ws.cells.last_cell.row, file.cols.index("id") + 1)).end("up").row
            if last_row < file.first_data_row:
                continue
            rows = ws.range(
                (file.first_data_row, 1),
                (last_row, len(file.cols)),
            ).options(ndim=2).value # Prevent a single returned row from being a 1D list

            for row in rows:
                id_ = row[file.cols.index("id")]
                qty = row[file.cols.index("qty")]
                sell_target_rule = row[file.cols.index("sell_target_rule")]
                buy_target_rule = row[file.cols.index("buy_target_rule")]

                # Skip cards that are only suggestions
                if id_ is None or (qty <= 0 and not (sell_target_rule or buy_target_rule)):
                    continue

                wishlist_handler.add_to_wishlist(int(id_), "dump", base_dir=file.wishlist_dir)

            wb.close()
    finally:
        if excel_app is not None:
            excel_app.quit()

    wishlists = wishlist_handler.flush()
    if len(wishlists) == 0:
        raise RuntimeError("Failed to dump ids")

    return wishlists[0]
