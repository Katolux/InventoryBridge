from app.database import execute, get_db


class InventoryRepository:
    """SQLite persistence for resumable inventory sessions."""

    def list_sessions(self) -> list[dict]:
        rows = get_db().execute(
            """
            SELECT id, workbook_name, upload_path, working_path, selected_sheet, source_sheet,
                   target_sheet, inventory_mode, export_path, export_name_suffix, session_display_name,
                   export_warning,
                   status, created_at, updated_at
            FROM inventory_sessions
            ORDER BY updated_at DESC, id DESC
            """
        ).fetchall()
        return [dict(row) for row in rows]

    def list_resumable_sessions(self) -> list[dict]:
        rows = get_db().execute(
            """
            SELECT id, workbook_name, upload_path, working_path, selected_sheet, source_sheet,
                   target_sheet, inventory_mode, export_path, export_name_suffix, session_display_name,
                   export_warning,
                   status, created_at, updated_at
            FROM inventory_sessions
            WHERE status IN ('created', 'sheet_selected', 'editing', 'saved', 'in_progress')
            ORDER BY updated_at DESC, id DESC
            """
        ).fetchall()
        return [dict(row) for row in rows]

    def list_exported_sessions(self) -> list[dict]:
        rows = get_db().execute(
            """
            SELECT id, workbook_name, selected_sheet, source_sheet, target_sheet, inventory_mode,
                   export_path, export_name_suffix, session_display_name, export_warning, status, updated_at
            FROM inventory_sessions
            WHERE export_path IS NOT NULL AND export_path != ''
            ORDER BY updated_at DESC, id DESC
            """
        ).fetchall()
        return [dict(row) for row in rows]

    def get_session(self, session_id: int) -> dict | None:
        row = get_db().execute(
            """
            SELECT id, workbook_name, upload_path, working_path, selected_sheet, source_sheet,
                   target_sheet, inventory_mode, export_path, export_name_suffix, session_display_name,
                   export_warning,
                   status, created_at, updated_at
            FROM inventory_sessions
            WHERE id = ?
            """,
            (session_id,),
        ).fetchone()
        return dict(row) if row else None

    def create_session(self, workbook_name: str, upload_path: str) -> int:
        cursor = execute(
            """
            INSERT INTO inventory_sessions (workbook_name, upload_path)
            VALUES (?, ?)
            """,
            (workbook_name, upload_path),
        )
        return int(cursor.lastrowid)

    def set_selected_sheet(
        self,
        session_id: int,
        source_sheet: str,
        target_sheet: str,
        inventory_mode: str,
        export_name_suffix: str = "",
        session_display_name: str = "",
    ) -> None:
        execute(
            """
            UPDATE inventory_sessions
            SET selected_sheet = ?, source_sheet = ?, target_sheet = ?, inventory_mode = ?,
                export_name_suffix = ?, session_display_name = ?, export_warning = NULL,
                status = 'sheet_selected', updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (
                target_sheet,
                source_sheet,
                target_sheet,
                inventory_mode,
                export_name_suffix,
                session_display_name,
                session_id,
            ),
        )

    def replace_inventory_rows(self, session_id: int, rows: list[dict]) -> None:
        db = get_db()
        db.execute("DELETE FROM inventory_rows WHERE session_id = ?", (session_id,))
        if rows:
            db.executemany(
                """
                INSERT INTO inventory_rows (
                    session_id, source_sheet, target_sheet, section_name, row_number, item,
                    supplier, unit, original_quantity, current_quantity, original_price, current_price,
                    quantity_column, price_column, is_new, display_order
                )
                VALUES (
                    :session_id, :source_sheet, :target_sheet, :section_name, :row_number, :item,
                    :supplier, :unit, :original_quantity, :current_quantity, :original_price, :current_price,
                    :quantity_column, :price_column, :is_new, :display_order
                )
                """,
                rows,
            )
        db.commit()

    def list_inventory_rows(self, session_id: int) -> list[dict]:
        rows = get_db().execute(
            """
            SELECT id, session_id, source_sheet, target_sheet, section_name, row_number, item,
                   supplier, unit, original_quantity, current_quantity, original_price, current_price,
                   quantity_column, price_column, is_new, display_order, created_at, updated_at
            FROM inventory_rows
            WHERE session_id = ?
            ORDER BY display_order ASC, id ASC
            """,
            (session_id,),
        ).fetchall()
        return [dict(row) for row in rows]

    def save_inventory_rows(self, session_id: int, rows: list[dict]) -> None:
        db = get_db()
        db.executemany(
            """
            UPDATE inventory_rows
            SET current_quantity = :current_quantity,
                current_price = :current_price,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = :id AND session_id = :session_id
            """,
            [
                {
                    "id": row["id"],
                    "session_id": session_id,
                    "current_quantity": row.get("current_quantity", ""),
                    "current_price": row.get("current_price", ""),
                }
                for row in rows
            ],
        )
        db.execute(
            """
            UPDATE inventory_sessions
            SET status = 'editing', updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (session_id,),
        )
        db.commit()

    def clear_new_year_template_quantities(self, session_id: int) -> int:
        cursor = execute(
            """
            UPDATE inventory_rows
            SET current_quantity = '',
                updated_at = CURRENT_TIMESTAMP
            WHERE session_id = ?
              AND is_new = 0
              AND current_quantity IS NOT NULL
              AND trim(current_quantity) != ''
              AND current_quantity = original_quantity
            """,
            (session_id,),
        )
        return int(cursor.rowcount)

    def add_inventory_row(self, row: dict) -> int:
        cursor = execute(
            """
            INSERT INTO inventory_rows (
                session_id, source_sheet, target_sheet, section_name, row_number, item,
                supplier, unit, original_quantity, current_quantity, original_price, current_price,
                quantity_column, price_column, is_new, display_order
            )
            VALUES (
                :session_id, :source_sheet, :target_sheet, :section_name, :row_number, :item,
                :supplier, :unit, :original_quantity, :current_quantity, :original_price, :current_price,
                :quantity_column, :price_column, :is_new, :display_order
            )
            """,
            row,
        )
        execute(
            """
            UPDATE inventory_sessions
            SET status = 'editing', updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (row["session_id"],),
        )
        return int(cursor.lastrowid)

    def save_quantity_change(
        self,
        session_id: int,
        sheet_name: str,
        row_number: int,
        column_letter: str,
        value: str,
    ) -> None:
        execute(
            """
            INSERT INTO inventory_changes (session_id, sheet_name, row_number, column_letter, value)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(session_id, sheet_name, row_number, column_letter)
            DO UPDATE SET value = excluded.value, updated_at = CURRENT_TIMESTAMP
            """,
            (session_id, sheet_name, row_number, column_letter, value),
        )
        execute(
            """
            UPDATE inventory_sessions
            SET status = 'editing', updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (session_id,),
        )

    def save_quantity_changes(self, changes: list[dict]) -> None:
        if not changes:
            return
        db = get_db()
        db.executemany(
            """
            INSERT INTO inventory_changes (session_id, sheet_name, row_number, column_letter, value)
            VALUES (:session_id, :sheet_name, :row_number, :column_letter, :value)
            ON CONFLICT(session_id, sheet_name, row_number, column_letter)
            DO UPDATE SET value = excluded.value, updated_at = CURRENT_TIMESTAMP
            """,
            changes,
        )
        db.execute(
            """
            UPDATE inventory_sessions
            SET status = 'editing', updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (changes[0]["session_id"],),
        )
        db.commit()

    def get_quantity_changes(self, session_id: int, sheet_name: str) -> dict[tuple[int, str], str]:
        rows = get_db().execute(
            """
            SELECT row_number, column_letter, value
            FROM inventory_changes
            WHERE session_id = ? AND sheet_name = ?
            """,
            (session_id, sheet_name),
        ).fetchall()
        return {
            (int(row["row_number"]), row["column_letter"]): row["value"]
            for row in rows
        }

    def set_export_path(self, session_id: int, export_path: str, warning: str | None = None) -> None:
        execute(
            """
            UPDATE inventory_sessions
            SET export_path = ?, export_warning = ?, status = 'exported', updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (export_path, warning, session_id),
        )

    def delete_session(self, session_id: int) -> None:
        execute("DELETE FROM inventory_changes WHERE session_id = ?", (session_id,))
        execute("DELETE FROM inventory_rows WHERE session_id = ?", (session_id,))
        execute("DELETE FROM inventory_sessions WHERE id = ?", (session_id,))
