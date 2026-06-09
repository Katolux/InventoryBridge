from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell


@dataclass(frozen=True)
class DetectedInventoryTable:
    sheet_name: str
    header_row: int
    columns: dict[str, int]
    section_name: str


@dataclass(frozen=True)
class InventoryRow:
    sheet_name: str
    section_name: str
    row_number: int
    item: object
    supplier: object
    unit: object
    quantity: object
    price: object
    total: object
    quantity_column: str
    price_column: str
    quantity_is_formula: bool
    total_is_formula: bool
    quantity_changed: bool


class ExcelReader:
    """Read workbook metadata without mutating the source workbook."""

    REQUIRED_HEADER_TERMS = {
        "supplier": {"lieferant", "supplier"},
        "quantity": {"anzahl", "menge", "quantity", "count", "bestand"},
        "price": {"preis", "price"},
        "total": {"total", "summe", "value"},
    }

    COLUMN_MAP = {
        "item": 1,
        "supplier": 2,
        "unit": 3,
        "quantity": 4,
        "price": 5,
        "total": 6,
    }

    def list_sheets(self, workbook_path: Path) -> list[str]:
        workbook = load_workbook(workbook_path, read_only=True, data_only=False)
        try:
            return list(workbook.sheetnames)
        finally:
            workbook.close()

    def inspect_workbook(self, workbook_path: Path) -> list[DetectedInventoryTable]:
        workbook = load_workbook(workbook_path, read_only=True, data_only=False)
        try:
            tables: list[DetectedInventoryTable] = []
            for sheet_name in workbook.sheetnames:
                tables.extend(self.detect_sections(workbook_path, sheet_name))
            return tables
        finally:
            workbook.close()

    def detect_sections(self, workbook_path: Path, sheet_name: str) -> list[DetectedInventoryTable]:
        workbook = load_workbook(workbook_path, read_only=True, data_only=False)
        try:
            worksheet = workbook[sheet_name]
            sections: list[DetectedInventoryTable] = []
            for row in worksheet.iter_rows():
                if self._is_section_header(row):
                    section_name = self._display_value(row[0].value)
                    sections.append(
                        DetectedInventoryTable(
                            sheet_name=sheet_name,
                            header_row=int(row[0].row),
                            section_name=section_name,
                            columns=dict(self.COLUMN_MAP),
                        )
                    )
            return sections
        finally:
            workbook.close()

    def extract_inventory_rows(
        self,
        workbook_path: Path,
        sheet_name: str,
        changes: dict[tuple[int, str], str] | None = None,
    ) -> list[InventoryRow]:
        changes = changes or {}
        workbook = load_workbook(workbook_path, read_only=True, data_only=False)
        try:
            worksheet = workbook[sheet_name]
            sections = self._sections_for_open_sheet(worksheet)
            rows: list[InventoryRow] = []
            for index, section in enumerate(sections):
                next_header = sections[index + 1].header_row if index + 1 < len(sections) else worksheet.max_row + 1
                for row_number in range(section.header_row + 1, next_header):
                    item_cell = worksheet.cell(row=row_number, column=self.COLUMN_MAP["item"])
                    quantity_cell = worksheet.cell(row=row_number, column=self.COLUMN_MAP["quantity"])
                    if not self._is_inventory_data_row(item_cell, quantity_cell):
                        continue

                    quantity_column = "D"
                    change_key = (row_number, quantity_column)
                    quantity_value = changes.get(change_key, quantity_cell.value)
                    total_cell = worksheet.cell(row=row_number, column=self.COLUMN_MAP["total"])
                    rows.append(
                        InventoryRow(
                            sheet_name=sheet_name,
                            section_name=section.section_name,
                            row_number=row_number,
                            item=item_cell.value,
                            supplier=worksheet.cell(row=row_number, column=self.COLUMN_MAP["supplier"]).value,
                            unit=worksheet.cell(row=row_number, column=self.COLUMN_MAP["unit"]).value,
                            quantity=quantity_value,
                            price=worksheet.cell(row=row_number, column=self.COLUMN_MAP["price"]).value,
                            total=total_cell.value,
                            quantity_column=quantity_column,
                            price_column="E",
                            quantity_is_formula=self._is_formula(quantity_cell),
                            total_is_formula=self._is_formula(total_cell),
                            quantity_changed=change_key in changes,
                        )
                    )
            return rows
        finally:
            workbook.close()

    def _sections_for_open_sheet(self, worksheet) -> list[DetectedInventoryTable]:
        sections: list[DetectedInventoryTable] = []
        for row in worksheet.iter_rows():
            if self._is_section_header(row):
                sections.append(
                    DetectedInventoryTable(
                        sheet_name=worksheet.title,
                        header_row=int(row[0].row),
                        section_name=self._display_value(row[0].value),
                        columns=dict(self.COLUMN_MAP),
                    )
                )
        return sections

    def _is_section_header(self, row: tuple[Cell, ...]) -> bool:
        values = [self._normalized_value(cell.value) for cell in row[:6]]
        if len(values) < 6:
            return False

        return (
            bool(values[0])
            and values[1] in self.REQUIRED_HEADER_TERMS["supplier"]
            and values[3] in self.REQUIRED_HEADER_TERMS["quantity"]
            and values[4] in self.REQUIRED_HEADER_TERMS["price"]
            and values[5] in self.REQUIRED_HEADER_TERMS["total"]
        )

    def _is_inventory_data_row(self, item_cell: Cell, quantity_cell: Cell) -> bool:
        if item_cell.value in (None, ""):
            return False
        return quantity_cell.value not in (None, "")

    def _is_formula(self, cell: Cell) -> bool:
        return isinstance(cell.value, str) and cell.value.startswith("=")

    def _normalized_value(self, value: object) -> str:
        return str(value).strip().lower() if value is not None else ""

    def _display_value(self, value: object) -> str:
        return str(value).strip() if value is not None else ""
