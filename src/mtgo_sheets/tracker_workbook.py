import sqlite3
from types import TracebackType
from typing import Any, Self

import xlwings as xw

from mtgo_sheets import util
from mtgo_sheets.config import CONFIG, XlsxFile
from mtgo_sheets.models import CardRow

STATUS_CELL = (1, 2) # Holds 'last modified' date and error status (color)
ERROR_COLOR = (255, 0, 0) # Red to be placed on the status cell to indicate a failed update
SUGGESTION_ARGS_LABEL = "Suggestion Args"
BLACKLIST_LABEL = "Blacklist (ab;cd)"

class TrackerWorkbook:
    """Manage spreadsheet I/O and lifecycle for one Excel file."""

    def __init__(self, xlsx_cfg: XlsxFile, excel_app: xw.App) -> None:
        self.cfg = xlsx_cfg
        self.excel_app = excel_app
        self.wb: xw.Book | None = None
        self.ws: xw.Sheet | None = None

    def __enter__(self) -> Self:
        """Open the tracker file. Create it and initialize the header if it doesn't yet exist."""
        if not self.cfg.path.exists():
            temp_book = self.excel_app.books.add()
            temp_book.sheets[0].range((self.cfg.first_data_row - 1, 1)).value = [self.cfg.cols]
            temp_book.save(self.cfg.path)
            temp_book.close()

        util.assert_editable(self.cfg.path)
        self.wb = self.excel_app.books.open(self.cfg.path)
        self.ws = self.wb.sheets[0]
        self._init_headers()
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc_val: BaseException | None,
        exc_tb: TracebackType | None,
    ) -> None:
        """Close the workbook. Mark the 'last modified' cell in the top row red if a previous writeback failed."""
        # Set status red to indicate an update failure if one occurred
        if self.ws is not None:
            self.ws.cells(*STATUS_CELL).color = None if exc_type is None else ERROR_COLOR

        if self.wb is not None:
            if exc_type is None:
                self.wb.save()
            self.wb.close()

    def _init_headers(self) -> None:
        """Add the table header and blacklist entry cell label if they don't already exist."""
        assert self.ws is not None
        keys = CONFIG.lists.suggestion_option_keys
        label_cell = self.ws.cells(self.cfg.suggestions_top_row - 1, self.cfg.suggestions_left_col)
        if label_cell.value != SUGGESTION_ARGS_LABEL:
            label_cell.value = SUGGESTION_ARGS_LABEL
            for i, key in enumerate(keys):
                self.ws.cells(self.cfg.suggestions_top_row + i, self.cfg.suggestions_left_col).value = key
                self.ws.cells(self.cfg.suggestions_top_row + i, self.cfg.suggestions_left_col + 1).value = ""

        blacklist_label = self.ws.cells(self.cfg.blacklist_row, self.cfg.blacklist_col - 1)
        if not blacklist_label.value:
            blacklist_label.value = BLACKLIST_LABEL

    def parse_cards_from_sheet(self, conn: sqlite3.Connection) -> list[CardRow]:
        """Parse card data from each row of the sheet and return a CardRow for each.

        Try to determine ids for cards that don't have one listed.
        """
        assert self.ws is not None
        last_row = self.ws.range((self.ws.cells.last_cell.row, self.cfg.cols.index("id") + 1)).end("up").row
        rows = self.ws.range(
            (self.cfg.first_data_row, 1),
            (last_row, len(self.cfg.cols)),
        ).value

        if last_row < self.cfg.first_data_row:
            return []

        if last_row == self.cfg.first_data_row:
            # If there is only 1 row xlwings will return a 1D list. Force rows to always be 2D
            rows = [rows]

        parsed_vals: list[CardRow] = []

        for row_vals in rows:
            vals = {self.cfg.cols[col]: row_vals[col] for col in range(len(self.cfg.cols))}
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

    def parse_suggestion_opts_from_sheet(self) -> dict[str, Any]:
        """Return the selected suggestion options from the sheet."""
        assert self.ws is not None
        keys = CONFIG.lists.suggestion_option_keys
        num_keys = len(keys)
        opts = dict.fromkeys(keys, None)

        # Read args
        opt_range = self.ws.range(
            (self.cfg.suggestions_top_row, self.cfg.suggestions_left_col),
            (self.cfg.suggestions_top_row + num_keys - 1, self.cfg.suggestions_left_col + 1),
        ).value

        for name, val in opt_range:
            if val:
                opts[name] = val

        return opts

    def parse_blacklist_from_sheet(self) -> list[str]:
        """Return and clear the list of cards typed by the user in the blacklist entry cell."""
        assert self.ws is not None
        blacklist_cell = self.ws.cells(self.cfg.blacklist_row, self.cfg.blacklist_col)
        blacklist = blacklist_cell.value # User-typed cards
        blacklist_cell.value = ""

        if blacklist is None:
            return []

        return [card.strip() for card in blacklist.split(";")]

    def write_back_card_rows(self, output_rows: list[CardRow]) -> None:
        """Update spreadsheet with the new card rows."""
        assert self.ws is not None and self.wb is not None
        last_row = self.ws.range((self.ws.cells.last_cell.row, self.cfg.cols.index("id") + 1)).end("up").row
        if last_row >= self.cfg.first_data_row:
            self.ws.range(
                (self.cfg.first_data_row, 1),
                (last_row, len(self.cfg.cols)),
            ).clear_contents()

        output = [[row.get(col, "") for col in self.cfg.cols] for row in output_rows]
        self.ws.range((self.cfg.first_data_row, 1)).value = output
        self.ws.cells(*STATUS_CELL).value = f"Last updated: {CONFIG.today}"

        # Verify that the file actually saved (i.e. no other process locked the spreadsheet)
        old_mod_time = self.cfg.path.stat().st_mtime
        self.wb.save()
        if self.cfg.path.stat().st_mtime == old_mod_time:
            raise OSError("Unable to save the Excel file. Make sure that it is not opened in another process")

        print(f"Successfully updated {self.cfg.path}\n")
