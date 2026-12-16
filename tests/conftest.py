from __future__ import annotations

import os
import sqlite3
from collections.abc import Generator
from pathlib import Path
from typing import Any

import pytest

from mtgo_sheets import config, db, tracker
from mtgo_sheets.models import CardDef
from tests.helpers import make_card_def
from tests.xlsx_fakes import FakeApp, FakeBook

# Override config.toml with the main test configuration
os.environ["MTGO_SHEETS_CONFIG"] = str(Path(__file__).with_name("mock0.toml"))

@pytest.fixture
def fake_app(monkeypatch: pytest.MonkeyPatch) -> Any:
    """Provide a FakeApp and patch xw.App and xw.Book."""
    app = FakeApp()

    # Route calls like xw.App(visible=False) to this fake app
    monkeypatch.setattr("mtgo_sheets.tracker.xw.App", lambda *args, **kwargs: app)
    monkeypatch.setattr("mtgo_sheets.wishlist.xw.App", lambda *args, **kwargs: app)

    # Make xw.Book() calls use this app instead of launching a new excel insteance
    monkeypatch.setattr("mtgo_sheets.tracker.xw.Book", FakeBook)
    return app

@pytest.fixture
def xlsx_cfg(tmp_path: Path) -> Generator[config.XlsxFile]:
    """Provide an active XlsxFile config with all file paths routed to pytest's tmp_path."""
    base_file = config.CONFIG.xlsx["main"]
    file_cfg = base_file.model_copy(
        update={
            "path": tmp_path / "sheet.xlsx",
            "log_path": tmp_path / "log.xlsx",
            "wishlist_dir": tmp_path / "wishlists",
            "suggestion_card_blacklist": tmp_path / "blacklist.json",
        }
    )
    # Set the active sheet context required by tracker helper functions
    current_xlsx_var = getattr(tracker, "_CURRENT_XLSX")
    token = current_xlsx_var.set(file_cfg)
    yield file_cfg
    current_xlsx_var.reset(token)


@pytest.fixture
def sample_card_def() -> CardDef:
    """Default CardDef instance for single-card unit tests."""
    return make_card_def()


@pytest.fixture
def db_conn() -> Generator[sqlite3.Connection]:
    conn = sqlite3.connect(":memory:", autocommit=False)
    conn.create_function("REGEXP", 2, db.regexp)
    db.init_db(conn)
    yield conn
    conn.close()
