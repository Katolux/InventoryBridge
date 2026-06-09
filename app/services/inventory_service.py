from datetime import datetime
from pathlib import Path
from shutil import copy2
import re

from werkzeug.datastructures import FileStorage
from werkzeug.utils import secure_filename

from app.repositories.inventory_repository import InventoryRepository
from app.services.excel_reader import ExcelReader, InventoryRow
from app.services.excel_writer import ExcelWriter


class InventoryService:
    """Coordinates resumable inventory session workflows."""

    def __init__(
        self,
        repository: InventoryRepository | None = None,
        reader: ExcelReader | None = None,
        writer: ExcelWriter | None = None,
    ) -> None:
        self.repository = repository or InventoryRepository()
        self.reader = reader or ExcelReader()
        self.writer = writer or ExcelWriter()

    def list_sessions(self) -> list[dict]:
        return [self._with_session_display_name(session) for session in self.repository.list_resumable_sessions()]

    def list_exports(self) -> list[dict]:
        exports = []
        for session in self.repository.list_exported_sessions():
            export_path = Path(session["export_path"])
            item = dict(session)
            item["export_name"] = export_path.name
            item = self._with_session_display_name(item)
            exports.append(item)
        return exports

    def get_session(self, session_id: int) -> dict | None:
        session = self.repository.get_session(session_id)
        return self._with_session_display_name(session) if session else None

    def create_session(self, workbook_name: str, upload_path: str) -> int:
        return self.repository.create_session(workbook_name=workbook_name, upload_path=upload_path)

    def create_session_from_upload(self, workbook: FileStorage, upload_folder: Path) -> int:
        upload_folder.mkdir(parents=True, exist_ok=True)
        filename = secure_filename(workbook.filename or "inventory.xlsx")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        upload_path = upload_folder / f"{timestamp}_{filename}"
        workbook.save(upload_path)
        return self.create_session(workbook_name=filename, upload_path=str(upload_path))

    def create_session_from_sample(self, sample_path: Path, upload_folder: Path) -> int:
        upload_folder.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        upload_path = upload_folder / f"{timestamp}_{sample_path.name}"
        copy2(sample_path, upload_path)
        return self.create_session(workbook_name=sample_path.name, upload_path=str(upload_path))

    def list_year_sheets(self, session_id: int) -> list[str]:
        session = self._require_session(session_id)
        return self.reader.list_sheets(Path(session["upload_path"]))

    def select_sheet(
        self,
        session_id: int,
        sheet_name: str,
        export_name_suffix: str = "",
        inventory_mode: str = "existing",
        target_year: str = "",
    ) -> None:
        available_sheets = self.list_year_sheets(session_id)
        if sheet_name not in available_sheets:
            raise ValueError("Selected sheet does not exist in this workbook.")
        if inventory_mode not in {"existing", "new_year"}:
            raise ValueError("Unsupported inventory mode.")

        target_sheet = sheet_name
        if inventory_mode == "new_year":
            target_sheet = self._clean_year(target_year)
            if not target_sheet:
                raise ValueError("Please enter a target inventory year.")
            if target_sheet in available_sheets:
                raise ValueError("Target year already exists. Select that sheet to edit it.")

        clean_suffix = self._clean_export_suffix(export_name_suffix)
        self.repository.set_selected_sheet(
            session_id=session_id,
            source_sheet=sheet_name,
            target_sheet=target_sheet,
            inventory_mode=inventory_mode,
            export_name_suffix=clean_suffix,
            session_display_name=self._session_display_name(
                target_sheet=target_sheet,
                export_name_suffix=clean_suffix,
            ),
        )
        self._cache_inventory_rows(
            session_id,
            source_sheet=sheet_name,
            target_sheet=target_sheet,
            inventory_mode=inventory_mode,
        )

    def get_inventory_rows(self, session_id: int) -> list[dict]:
        session = self._require_session(session_id)
        self._require_selected_sheet(session)
        if session.get("inventory_mode") == "new_year" and session.get("status") == "sheet_selected":
            self.repository.clear_new_year_template_quantities(session_id)
        rows = self.repository.list_inventory_rows(session_id)
        source_sheet = session.get("source_sheet") or session.get("selected_sheet")
        target_sheet = session.get("target_sheet") or session.get("selected_sheet")
        if not rows and source_sheet and target_sheet:
            self._cache_inventory_rows(
                session_id,
                source_sheet,
                target_sheet,
                inventory_mode=session.get("inventory_mode") or "existing",
            )
            rows = self.repository.list_inventory_rows(session_id)
        return [self._with_row_flags(row) for row in rows]

    def get_sections(self, session_id: int) -> list[dict]:
        session = self._require_session(session_id)
        sheet_name = self._require_selected_sheet(session)
        sections = self.reader.detect_sections(Path(session["upload_path"]), sheet_name)
        return [
            {
                "sheet_name": section.sheet_name,
                "header_row": section.header_row,
                "section_name": section.section_name,
            }
            for section in sections
        ]

    def save_quantity(self, session_id: int, row_number: int, value: str) -> None:
        session = self._require_session(session_id)
        sheet_name = self._require_selected_sheet(session)
        rows = self.get_inventory_rows(session_id)
        editable_rows = {
            row["row_number"]: row
            for row in rows
            if row.get("row_number") is not None
        }
        if row_number not in editable_rows:
            raise ValueError("That row is not editable.")
        row = editable_rows[row_number]
        self.repository.save_inventory_rows(
            session_id,
            [{"id": row["id"], "current_quantity": value, "current_price": row.get("current_price") or ""}],
        )

    def save_quantities(self, session_id: int, quantities: dict[str, str]) -> int:
        session = self._require_session(session_id)
        self._require_selected_sheet(session)
        rows_by_id = {str(row["id"]): row for row in self.repository.list_inventory_rows(session_id)}
        rows_to_save = []
        for row_id, row in rows_by_id.items():
            rows_to_save.append(
                {
                    "id": row["id"],
                    "current_quantity": quantities.get(f"quantity_{row_id}", row.get("current_quantity") or ""),
                    "current_price": quantities.get(f"price_{row_id}", row.get("current_price") or ""),
                }
            )
        self.repository.save_inventory_rows(session_id, rows_to_save)
        return len(rows_to_save)

    def add_new_item(self, session_id: int, item: str, supplier: str, unit: str, quantity: str, price: str) -> None:
        session = self._require_session(session_id)
        self._require_selected_sheet(session)
        item = item.strip()
        if not item:
            raise ValueError("Please enter an item name.")
        rows = self.repository.list_inventory_rows(session_id)
        display_order = min([int(row["display_order"]) for row in rows], default=1) - 1
        self.repository.add_inventory_row(
            {
                "session_id": session_id,
                "source_sheet": session["source_sheet"] or session["selected_sheet"],
                "target_sheet": session["target_sheet"] or session["selected_sheet"],
                "section_name": "New items",
                "row_number": None,
                "item": item,
                "supplier": supplier.strip(),
                "unit": unit.strip(),
                "original_quantity": "",
                "current_quantity": quantity.strip(),
                "original_price": "",
                "current_price": price.strip(),
                "quantity_column": "D",
                "price_column": "E",
                "is_new": 1,
                "display_order": display_order,
            }
        )

    def export_session(self, session_id: int, export_folder: Path) -> Path:
        session = self._require_session(session_id)
        target_sheet = self._require_selected_sheet(session)
        source_path = Path(session["upload_path"])
        export_path = self._next_export_path(export_folder, source_path, target_sheet, session.get("export_name_suffix") or "")
        written_path, warning = self.writer.create_updated_copy(
            source_path=source_path,
            export_path=export_path,
            source_sheet=session.get("source_sheet") or target_sheet,
            target_sheet=target_sheet,
            inventory_mode=session.get("inventory_mode") or "existing",
            rows=self.repository.list_inventory_rows(session_id),
        )
        self.repository.set_export_path(session_id, str(written_path), warning)
        return written_path

    def delete_session(self, session_id: int, working_folder: Path) -> None:
        session = self._require_session(session_id)
        working_path = session.get("working_path")
        if working_path:
            path = Path(working_path)
            try:
                if path.resolve().is_relative_to(working_folder.resolve()) and path.exists():
                    path.unlink()
            except OSError:
                pass
        self.repository.delete_session(session_id)

    def _next_export_path(self, export_folder: Path, source_path: Path, sheet_name: str, suffix: str) -> Path:
        export_folder.mkdir(parents=True, exist_ok=True)
        base_name = self._export_base_name(source_path, sheet_name, suffix)
        candidate = export_folder / f"{base_name}.xlsx"
        version = 2
        while candidate.exists():
            candidate = export_folder / f"{base_name}_v{version}.xlsx"
            version += 1
        return candidate

    def _export_base_name(self, source_path: Path, sheet_name: str, suffix: str) -> str:
        workbook_stem = source_path.stem
        prefix = secure_filename(workbook_stem) or "inventory"
        year = self._clean_filename_part(sheet_name) or datetime.now().strftime("%Y")
        clean_suffix = self._clean_export_suffix(suffix)
        if clean_suffix:
            return f"{prefix}_{year}_{clean_suffix}"
        return f"{prefix}_{year}"

    def _cache_inventory_rows(
        self,
        session_id: int,
        source_sheet: str,
        target_sheet: str,
        inventory_mode: str = "existing",
    ) -> None:
        session = self._require_session(session_id)
        extracted_rows = self.reader.extract_inventory_rows(Path(session["upload_path"]), source_sheet)
        cached_rows = []
        for display_order, row in enumerate(extracted_rows, start=1):
            cached_rows.append(
                {
                    "session_id": session_id,
                    "source_sheet": source_sheet,
                    "target_sheet": target_sheet,
                    "section_name": row.section_name,
                    "row_number": row.row_number,
                    "item": self._string_value(row.item),
                    "supplier": self._string_value(row.supplier),
                    "unit": self._string_value(row.unit),
                    "original_quantity": self._string_value(row.quantity),
                    "current_quantity": self._string_value(row.quantity) if inventory_mode == "existing" else "",
                    "original_price": self._string_value(row.price),
                    "current_price": self._string_value(row.price),
                    "quantity_column": row.quantity_column,
                    "price_column": row.price_column,
                    "is_new": 0,
                    "display_order": display_order,
                }
            )
        self.repository.replace_inventory_rows(session_id, cached_rows)

    def _with_row_flags(self, row: dict) -> dict:
        current_quantity = row.get("current_quantity") or ""
        current_price = row.get("current_price") or ""
        original_price = row.get("original_price") or ""
        row = dict(row)
        row["quantity_changed"] = current_quantity.strip() != ""
        row["price_changed"] = current_price.strip() != original_price.strip()
        row["is_blank"] = current_quantity.strip() == ""
        row["changed"] = bool(row["quantity_changed"] or row["price_changed"] or row.get("is_new"))
        return row

    def _clean_year(self, value: str) -> str:
        cleaned = self._clean_filename_part(value)
        return cleaned if re.fullmatch(r"\d{4}", cleaned) else ""

    def _string_value(self, value: object) -> str:
        return "" if value is None else str(value)

    def _clean_export_suffix(self, suffix: str) -> str:
        return self._clean_filename_part(suffix).strip("_-")

    def _clean_filename_part(self, value: str) -> str:
        cleaned = secure_filename(str(value).strip())
        cleaned = re.sub(r"_+", "_", cleaned)
        return cleaned.strip("_")

    def _with_session_display_name(self, session: dict) -> dict:
        item = dict(session)
        item["session_display_name"] = (
            item.get("session_display_name")
            or self._session_display_name(
                target_sheet=item.get("target_sheet") or item.get("selected_sheet") or "",
                export_name_suffix=item.get("export_name_suffix") or "",
            )
            or item.get("workbook_name")
        )
        return item

    def _session_display_name(self, target_sheet: str, export_name_suffix: str = "") -> str:
        target = str(target_sheet or "").strip()
        suffix = re.sub(r"[_-]+", " ", str(export_name_suffix or "")).strip()
        if not target:
            return suffix
        if suffix:
            if suffix.casefold().startswith(target.casefold()):
                return suffix
            return f"{target} {suffix}"
        return f"Inventar {target}"

    def _require_session(self, session_id: int) -> dict:
        session = self.get_session(session_id)
        if session is None:
            raise ValueError("Inventory session was not found.")
        return session

    def _require_selected_sheet(self, session: dict) -> str:
        selected_sheet = session.get("selected_sheet")
        if not selected_sheet:
            raise ValueError("No active sheet has been selected.")
        return selected_sheet
