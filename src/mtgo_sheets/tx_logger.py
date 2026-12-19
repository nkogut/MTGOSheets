from pathlib import Path
from typing import Self

import xlwings as xw

from mtgo_sheets.config import CONFIG
from mtgo_sheets.models import Transaction
from mtgo_sheets.util import assert_editable


class TransactionLogger:
    """Maintain transaction records. Update an xlsx file with new and revised transactions."""

    def __init__(self, path: Path, cols: list[str], excel_app: xw.main.App) -> None:
        self.path = path
        self.cols = cols
        if not self.path.exists():
            self.wb = excel_app.books.add()
            self.ws = self.wb.sheets[0]
            self.ws.range((1, 1)).value = self.cols
            self.wb.save(path)
        else:
            assert_editable(self.path)
            self.wb = excel_app.books.open(self.path)
            self.ws = self.wb.sheets[0]

        self._load_stored_transactions()
        self.transactions: list[Transaction] = []
        self.revisions: list[tuple[int, Transaction]] = []
        self.closed = False

    def __enter__(self) -> Self:
        return self

    def __exit__(self, *_: object) -> None:
        if not self.closed:
            self.close()

    def add_transaction(self, tx: Transaction) -> None:
        """Insert calculated/metadata fields into a transaction and store them until writeback on close."""
        self._check_closed()
        tx.date = tx.date or CONFIG.today
        tx.price_total = tx.price_each * tx.qty
        if tx.net_each is not None:
            tx.net_total = tx.net_each * tx.qty

        if tx.action == "revise":
            self._revise_transaction(tx)
        else:
            self.transactions.append(tx)

    def get_last_transaction(self, id_: int) -> Transaction | None:
        """Return the last transaction for this id or None."""
        self._check_closed()
        idx = self._get_last_transaction_idx(id_)
        if idx is None:
            return None
        return self.stored_transactions[idx]

    def close(self) -> None:
        """Commit all changes, then saves and exits the log workbook."""
        self._check_closed()
        for idx, revision in self.revisions:
            rev_dict = revision.model_dump()
            self.ws.range((idx + 2, 1)).value = [rev_dict.get(col, "") for col in self.cols]

        if self.transactions:
            next_row = self.ws.range((self.ws.cells.last_cell.row, self.cols.index("id") + 1)).end("up").row + 1
            new_rows = []
            for transaction in self.transactions:
                tx_dict = transaction.model_dump()
                new_rows.append([tx_dict.get(col, "") for col in self.cols])
            self.ws.range((next_row, 1)).value = new_rows

        self.wb.save()
        self.wb.close()
        self.closed = True

    def _check_closed(self) -> None:
        if self.closed:
            raise RuntimeError("The logger is closed. Open a new instance for future usage")

    def _load_stored_transactions(self) -> None:
        """Read stored transactions from xlsx file and update self.stored_transactions."""
        last_row = self.ws.range((self.ws.cells.last_cell.row, self.cols.index("id") + 1)).end("up").row
        if last_row == 1:
            # no data rows, just the header
            self.stored_transactions = []
            return

        rows = self.ws.range((2, 1), (last_row, len(self.cols))).options(ndim=2).value
        self.stored_transactions = [
            Transaction(**dict(zip(self.cols, row, strict=True)))
            for row in rows
            if any(value is not None for value in row)
        ]

    def _get_last_transaction_idx(self, id_: int) -> int | None:
        """Return the index of the last transaction for this id or None.

        Index is equivalent to row (plus the offset for the header row).
        """
        return next(
            (i for i in range(len(self.stored_transactions) - 1, -1, -1)
            if self.stored_transactions[i].id == id_),
            None,
        )

    def _revise_transaction(self, revision: Transaction) -> None:
        """Replace a transaction that has already been comitted with a revised version."""
        self._check_closed()
        if (idx := self._get_last_transaction_idx(revision.id)) is None:
            return
        revision.action = revision.old_action or ""

        if revision.notes is None:
            revision.notes = ""
        revision.notes += f" - Revised {CONFIG.today} - original cmd: {revision.old_cmd}"
        self.revisions.append((idx, revision))
