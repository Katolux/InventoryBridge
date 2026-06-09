import sqlite3
from pathlib import Path
from typing import Any

from flask import Flask, current_app, g


SCHEMA = """
CREATE TABLE IF NOT EXISTS inventory_sessions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    workbook_name TEXT NOT NULL,
    upload_path TEXT NOT NULL,
    working_path TEXT,
    selected_sheet TEXT,
    source_sheet TEXT,
    target_sheet TEXT,
    inventory_mode TEXT NOT NULL DEFAULT 'existing',
    export_path TEXT,
    export_name_suffix TEXT,
    session_display_name TEXT,
    export_warning TEXT,
    status TEXT NOT NULL DEFAULT 'created',
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS inventory_changes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    session_id INTEGER NOT NULL,
    sheet_name TEXT NOT NULL,
    row_number INTEGER NOT NULL,
    column_letter TEXT NOT NULL,
    value TEXT NOT NULL,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(session_id, sheet_name, row_number, column_letter),
    FOREIGN KEY(session_id) REFERENCES inventory_sessions(id)
);

CREATE TABLE IF NOT EXISTS inventory_rows (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    session_id INTEGER NOT NULL,
    source_sheet TEXT NOT NULL,
    target_sheet TEXT NOT NULL,
    section_name TEXT NOT NULL,
    row_number INTEGER,
    item TEXT NOT NULL,
    supplier TEXT,
    unit TEXT,
    original_quantity TEXT,
    current_quantity TEXT,
    original_price TEXT,
    current_price TEXT,
    quantity_column TEXT NOT NULL DEFAULT 'D',
    price_column TEXT NOT NULL DEFAULT 'E',
    is_new INTEGER NOT NULL DEFAULT 0,
    display_order INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(session_id) REFERENCES inventory_sessions(id)
);
"""


MIGRATIONS = {
    "inventory_sessions": {
        "selected_sheet": "ALTER TABLE inventory_sessions ADD COLUMN selected_sheet TEXT",
        "source_sheet": "ALTER TABLE inventory_sessions ADD COLUMN source_sheet TEXT",
        "target_sheet": "ALTER TABLE inventory_sessions ADD COLUMN target_sheet TEXT",
        "inventory_mode": "ALTER TABLE inventory_sessions ADD COLUMN inventory_mode TEXT NOT NULL DEFAULT 'existing'",
        "export_path": "ALTER TABLE inventory_sessions ADD COLUMN export_path TEXT",
        "export_name_suffix": "ALTER TABLE inventory_sessions ADD COLUMN export_name_suffix TEXT",
        "session_display_name": "ALTER TABLE inventory_sessions ADD COLUMN session_display_name TEXT",
        "export_warning": "ALTER TABLE inventory_sessions ADD COLUMN export_warning TEXT",
    }
}


def get_db() -> sqlite3.Connection:
    if "db" not in g:
        database_path = Path(current_app.instance_path) / current_app.config["DATABASE"]
        database_path.parent.mkdir(parents=True, exist_ok=True)
        g.db = sqlite3.connect(database_path)
        g.db.row_factory = sqlite3.Row

    return g.db


def close_db(error: Exception | None = None) -> None:
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db(app: Flask) -> None:
    Path(app.instance_path).mkdir(parents=True, exist_ok=True)

    for folder_key in ("UPLOAD_FOLDER", "EXPORT_FOLDER", "WORKING_FOLDER"):
        Path(app.config[folder_key]).mkdir(parents=True, exist_ok=True)

    with app.app_context():
        db = get_db()
        db.executescript(SCHEMA)
        _apply_migrations(db)
        db.commit()

    app.teardown_appcontext(close_db)


def execute(query: str, params: tuple[Any, ...] = ()) -> sqlite3.Cursor:
    db = get_db()
    cursor = db.execute(query, params)
    db.commit()
    return cursor


def _apply_migrations(db: sqlite3.Connection) -> None:
    for table_name, columns in MIGRATIONS.items():
        existing = {
            row["name"]
            for row in db.execute(f"PRAGMA table_info({table_name})").fetchall()
        }
        for column_name, statement in columns.items():
            if column_name not in existing:
                db.execute(statement)
