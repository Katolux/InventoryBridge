from pathlib import Path
from copy import copy
from shutil import copy2
from datetime import datetime
import hashlib
import logging
import re
from tempfile import NamedTemporaryFile
import xml.etree.ElementTree as ET
import zipfile

from flask import current_app, has_app_context
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as WorksheetImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, TwoCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D


LOGGER = logging.getLogger(__name__)
LOGO_WIDTH_EMU = 2600325
LOGO_HEIGHT_EMU = 2038350
DEFAULT_LOGO_FALLBACK_ANCHOR = "A317"
TITLE_TEXT = "Inventar Demo Restaurant"
TITLE_TEXT_NORMALIZED = TITLE_TEXT.casefold()
XML_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XML_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_NS_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
XML_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


class ExcelWriter:
    """Create updated workbook copies while preserving workbook layout."""

    def create_updated_copy(
        self,
        source_path: Path,
        export_path: Path,
        source_sheet: str,
        target_sheet: str,
        inventory_mode: str,
        rows: list[dict],
    ) -> tuple[Path, str | None]:
        export_path.parent.mkdir(parents=True, exist_ok=True)
        source_hash = self._file_hash(source_path)
        source_sheet_names = self._workbook_sheet_names(source_path)
        copy2(source_path, export_path)

        workbook = load_workbook(export_path)
        warning = None
        title_cell = None
        try:
            if inventory_mode == "new_year":
                if target_sheet in workbook.sheetnames:
                    raise ValueError("Target year already exists in this workbook.")
                source_worksheet = workbook[source_sheet]
                worksheet = workbook.copy_worksheet(source_worksheet)
                worksheet.title = target_sheet
                worksheet["A3"] = f"Per 31.12.{target_sheet}"
            else:
                worksheet = workbook[target_sheet]

            for row in rows:
                if int(row.get("is_new") or 0):
                    self._append_new_item(
                        worksheet,
                        row,
                        blank_quantity_as_zero=inventory_mode == "new_year",
                    )
                    continue
                row_number = row.get("row_number")
                if row_number is None:
                    continue
                quantity = (row.get("current_quantity") or "").strip()
                if inventory_mode == "new_year" and not quantity:
                    worksheet[f"{row.get('quantity_column') or 'D'}{row_number}"] = 0
                elif quantity:
                    worksheet[f"{row.get('quantity_column') or 'D'}{row_number}"] = self._coerce_excel_value(quantity)
                price = (row.get("current_price") or "").strip()
                original_price = (row.get("original_price") or "").strip()
                if price != original_price:
                    worksheet[f"{row.get('price_column') or 'E'}{row_number}"] = self._coerce_excel_value(price)

            title_cell = self._find_inventory_title_cell(worksheet)
            if not self._update_inventory_title(worksheet, target_sheet):
                warning = "Inventory title/date line was not detected; exported workbook was still created."
            self._add_logo_to_worksheet(
                worksheet=worksheet,
                source_path=source_path,
                source_sheet=source_sheet,
                title_cell=title_cell,
            )
            workbook.save(export_path)
        finally:
            workbook.close()

        self._verify_export(source_path, export_path, source_hash, source_sheet_names)
        self._verify_target_logo(export_path, target_sheet)
        return export_path, warning

    def _add_logo_to_worksheet(self, worksheet, source_path: Path, source_sheet: str, title_cell) -> None:
        if getattr(worksheet, "_images", []):
            return

        logo = WorksheetImage(self._logo_path())
        template_anchor = self._template_logo_anchor(source_path, source_sheet)
        if template_anchor is not None:
            logo.anchor = self._openpyxl_anchor(template_anchor)
        elif title_cell is not None:
            logo.width = 273
            logo.height = 214
            logo.anchor = f"A{max(1, int(title_cell.row) - 3)}"
        else:
            logo.width = 273
            logo.height = 214
            logo.anchor = self._fallback_logo_anchor()
            LOGGER.warning(
                "Could not detect a template image or inventory title row for sheet '%s'; using fallback logo anchor %s.",
                worksheet.title,
                logo.anchor,
            )
        worksheet.add_image(logo)
        if logo not in getattr(worksheet, "_images", []):
            raise ValueError(f"Logo could not be added to worksheet '{worksheet.title}'.")

    def _openpyxl_anchor(self, anchor: ET.Element):
        anchor_type = anchor.tag.split("}", 1)[-1]
        from_element = anchor.find(f"{{{XML_NS_DRAWING}}}from")
        if from_element is None:
            raise ValueError("Template logo anchor has no starting position.")
        start = self._anchor_marker(from_element)

        if anchor_type == "twoCellAnchor":
            to_element = anchor.find(f"{{{XML_NS_DRAWING}}}to")
            if to_element is None:
                raise ValueError("Template logo anchor has no ending position.")
            return TwoCellAnchor(
                editAs=anchor.attrib.get("editAs"),
                _from=start,
                to=self._anchor_marker(to_element),
            )

        ext_element = anchor.find(f"{{{XML_NS_DRAWING}}}ext")
        extent = XDRPositiveSize2D(
            cx=int(ext_element.attrib.get("cx", LOGO_WIDTH_EMU)) if ext_element is not None else LOGO_WIDTH_EMU,
            cy=int(ext_element.attrib.get("cy", LOGO_HEIGHT_EMU)) if ext_element is not None else LOGO_HEIGHT_EMU,
        )
        return OneCellAnchor(_from=start, ext=extent)

    def _anchor_marker(self, element: ET.Element) -> AnchorMarker:
        values = {
            child.tag.split("}", 1)[-1]: int(child.text or 0)
            for child in element
        }
        return AnchorMarker(
            col=values.get("col", 0),
            colOff=values.get("colOff", 0),
            row=values.get("row", 0),
            rowOff=values.get("rowOff", 0),
        )

    def _logo_path(self) -> Path:
        if has_app_context():
            return Path(current_app.config["RESOURCE_ROOT"]) / "app" / "static" / "images" / "logo.png"
        return Path(__file__).resolve().parent.parent / "static" / "images" / "logo.png"

    def _append_new_item(self, worksheet, row: dict, blank_quantity_as_zero: bool = False) -> None:
        section_row = self._find_or_create_new_items_section(worksheet)
        insert_row = section_row + 1
        while worksheet.cell(row=insert_row, column=1).value not in (None, ""):
            insert_row += 1
        worksheet.insert_rows(insert_row)
        worksheet.cell(row=insert_row, column=1, value=row.get("item") or "")
        worksheet.cell(row=insert_row, column=2, value=row.get("supplier") or "")
        worksheet.cell(row=insert_row, column=3, value=row.get("unit") or "")
        quantity = (row.get("current_quantity") or "").strip()
        worksheet.cell(
            row=insert_row,
            column=4,
            value=0 if blank_quantity_as_zero and not quantity else self._coerce_excel_value(quantity),
        )
        worksheet.cell(row=insert_row, column=5, value=self._coerce_excel_value(row.get("current_price") or ""))
        worksheet.cell(row=insert_row, column=6, value=f"=E{insert_row}*D{insert_row}")

    def _find_or_create_new_items_section(self, worksheet) -> int:
        for row in worksheet.iter_rows(min_col=1, max_col=1):
            value = row[0].value
            if isinstance(value, str) and value.strip().lower().startswith(("new items", "neue artikel")):
                return int(row[0].row)
        insert_row = worksheet.max_row + 2
        worksheet.cell(row=insert_row, column=1, value="New items / Neue Artikel")
        worksheet.cell(row=insert_row, column=2, value="Lieferant")
        worksheet.cell(row=insert_row, column=3, value="Einheit")
        worksheet.cell(row=insert_row, column=4, value="Anzahl")
        worksheet.cell(row=insert_row, column=5, value="Preis")
        worksheet.cell(row=insert_row, column=6, value="Total")
        return insert_row

    def _update_inventory_title(self, worksheet, target_year: str) -> bool:
        export_date = datetime.now().strftime("%d.%m.%Y")
        for row in worksheet.iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, str):
                    continue
                normalized = value.lower()
                if "inventar" not in normalized or "per" not in normalized:
                    continue
                updated = re.sub(r"\b20\d{2}\b", target_year, value, count=1)
                updated = re.sub(r"per\s+\d{2}\.\d{2}\.\d{4}", f"per {export_date}", updated)
                if updated == value:
                    updated = f"{value.rstrip()} per {export_date}"
                cell.value = updated
                return True
        return False

    def _find_inventory_title_cell(self, worksheet):
        for row in worksheet.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and TITLE_TEXT_NORMALIZED in value.casefold():
                    return cell
        return None

    def _ensure_generated_sheet_logo(
        self,
        source_path: Path,
        export_path: Path,
        source_sheet: str,
        target_sheet: str,
        title_cell,
    ) -> None:
        if self._sheet_has_embedded_image(export_path, target_sheet):
            return

        anchor = self._template_logo_anchor(source_path, source_sheet)
        if anchor is not None:
            self._insert_logo_into_sheet(export_path, target_sheet, anchor)
            return

        if title_cell is not None:
            self._insert_logo_into_sheet(export_path, target_sheet, self._title_logo_anchor(title_cell))
            return

        fallback_anchor = self._fallback_logo_anchor()
        LOGGER.warning(
            "Could not detect a template image or inventory title row for sheet '%s'; using fallback logo anchor %s.",
            target_sheet,
            fallback_anchor,
        )
        self._insert_logo_into_sheet(export_path, target_sheet, self._cell_logo_anchor(fallback_anchor))

    def _preserve_sheet_images(self, source_path: Path, export_path: Path, source_sheet: str, target_sheet: str) -> None:
        with zipfile.ZipFile(source_path, "r") as source_zip, zipfile.ZipFile(export_path, "r") as export_zip:
            source_sheet_path = self._sheet_xml_path(source_zip, source_sheet)
            target_sheet_path = self._sheet_xml_path(export_zip, target_sheet)
            if not source_sheet_path or not target_sheet_path:
                return

            source_sheet_xml = source_zip.read(source_sheet_path)
            drawing_element = self._extract_drawing_element(source_sheet_xml)
            source_rels_path = self._sheet_rels_path(source_sheet_path)
            if drawing_element is None or source_rels_path not in source_zip.namelist():
                return

            copied_parts = {
                name
                for name in source_zip.namelist()
                if name.startswith("xl/media/")
                or name.startswith("xl/drawings/")
                or name.startswith("xl/printerSettings/")
                or name == source_rels_path
            }
            copied_part_bytes = {name: source_zip.read(name) for name in copied_parts}

        target_rels_path = self._sheet_rels_path(target_sheet_path)
        with NamedTemporaryFile(delete=False, suffix=".xlsx", dir=export_path.parent) as temp_file:
            temp_path = Path(temp_file.name)

        try:
            with zipfile.ZipFile(export_path, "r") as old_zip, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as new_zip:
                for item in old_zip.infolist():
                    if item.filename == target_sheet_path:
                        target_xml = self._attach_drawing_element(old_zip.read(item.filename), drawing_element)
                        new_zip.writestr(item, target_xml)
                    elif item.filename == "[Content_Types].xml":
                        new_zip.writestr(item, self._merge_image_content_types(old_zip.read(item.filename), copied_part_bytes))
                    elif item.filename == target_rels_path:
                        new_zip.writestr(item, copied_part_bytes[source_rels_path])
                    elif item.filename in copied_part_bytes:
                        new_zip.writestr(item, copied_part_bytes[item.filename])
                    else:
                        new_zip.writestr(item, old_zip.read(item.filename))

                existing_names = set(old_zip.namelist())
                for part_name, content in copied_part_bytes.items():
                    output_name = target_rels_path if part_name == source_rels_path else part_name
                    if output_name not in existing_names:
                        new_zip.writestr(output_name, content)

            temp_path.replace(export_path)
        finally:
            if temp_path.exists():
                temp_path.unlink()

    def _sheet_xml_path(self, workbook_zip: zipfile.ZipFile, sheet_name: str) -> str | None:
        workbook_root = ET.fromstring(workbook_zip.read("xl/workbook.xml"))
        rels_root = ET.fromstring(workbook_zip.read("xl/_rels/workbook.xml.rels"))
        namespaces = {
            "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "pkg": "http://schemas.openxmlformats.org/package/2006/relationships",
        }
        relationships = {
            relationship.attrib["Id"]: relationship.attrib["Target"]
            for relationship in rels_root.findall("pkg:Relationship", namespaces)
        }
        for sheet in workbook_root.findall("main:sheets/main:sheet", namespaces):
            if sheet.attrib.get("name") != sheet_name:
                continue
            relationship_id = sheet.attrib.get(f"{{{namespaces['rel']}}}id")
            target = relationships.get(relationship_id or "")
            if not target:
                return None
            normalized = target.lstrip("/")
            if normalized.startswith("xl/"):
                return normalized
            return "xl/" + normalized
        return None

    def _sheet_rels_path(self, sheet_path: str) -> str:
        folder, filename = sheet_path.rsplit("/", 1)
        return f"{folder}/_rels/{filename}.rels"

    def _sheet_has_embedded_image(self, workbook_path: Path, sheet_name: str) -> bool:
        with zipfile.ZipFile(workbook_path, "r") as workbook_zip:
            sheet_path = self._sheet_xml_path(workbook_zip, sheet_name)
            if not sheet_path:
                return False
            sheet_xml = ET.fromstring(workbook_zip.read(sheet_path))
            drawing = sheet_xml.find(f"{{{XML_NS_MAIN}}}drawing")
            if drawing is None:
                return False
            rel_id = drawing.attrib.get(f"{{{XML_NS_REL}}}id")
            if not rel_id:
                return False
            rels_path = self._sheet_rels_path(sheet_path)
            if rels_path not in workbook_zip.namelist():
                return False
            rels_root = ET.fromstring(workbook_zip.read(rels_path))
            drawing_target = None
            for relationship in rels_root.findall(f"{{{XML_NS_PKG}}}Relationship"):
                if relationship.attrib.get("Id") == rel_id:
                    drawing_target = relationship.attrib.get("Target")
                    break
            if not drawing_target:
                return False
            drawing_path = self._resolve_relative_part(sheet_path, drawing_target)
            if drawing_path not in workbook_zip.namelist():
                return False
            drawing_root = ET.fromstring(workbook_zip.read(drawing_path))
            return drawing_root.find(f".//{{{XML_NS_A}}}blip") is not None

    def _template_logo_anchor(self, workbook_path: Path, sheet_name: str) -> ET.Element | None:
        with zipfile.ZipFile(workbook_path, "r") as workbook_zip:
            sheet_path = self._sheet_xml_path(workbook_zip, sheet_name)
            if not sheet_path:
                return None
            sheet_xml = ET.fromstring(workbook_zip.read(sheet_path))
            drawing = sheet_xml.find(f"{{{XML_NS_MAIN}}}drawing")
            if drawing is None:
                return None
            rel_id = drawing.attrib.get(f"{{{XML_NS_REL}}}id")
            rels_path = self._sheet_rels_path(sheet_path)
            if not rel_id or rels_path not in workbook_zip.namelist():
                return None
            rels_root = ET.fromstring(workbook_zip.read(rels_path))
            drawing_target = None
            for relationship in rels_root.findall(f"{{{XML_NS_PKG}}}Relationship"):
                if relationship.attrib.get("Id") == rel_id:
                    drawing_target = relationship.attrib.get("Target")
                    break
            if not drawing_target:
                return None
            drawing_path = self._resolve_relative_part(sheet_path, drawing_target)
            if drawing_path not in workbook_zip.namelist():
                return None
            drawing_root = ET.fromstring(workbook_zip.read(drawing_path))
            for anchor in drawing_root:
                if anchor.find(f".//{{{XML_NS_A}}}blip") is not None:
                    return copy(anchor)
        return None

    def _title_logo_anchor(self, title_cell) -> ET.Element:
        row = max(0, int(title_cell.row) - 4)
        col = max(0, int(title_cell.column) - 1)
        return self._one_cell_anchor(col=col, row=row)

    def _cell_logo_anchor(self, cell_reference: str) -> ET.Element:
        match = re.fullmatch(r"([A-Z]+)(\d+)", cell_reference.upper())
        if match is None:
            raise ValueError(f"Invalid fallback logo anchor: {cell_reference}")
        letters, row_text = match.groups()
        col = 0
        for letter in letters:
            col = (col * 26) + (ord(letter) - ord("A") + 1)
        return self._one_cell_anchor(col=col - 1, row=int(row_text) - 1)

    def _one_cell_anchor(self, col: int, row: int) -> ET.Element:
        anchor = ET.Element(f"{{{XML_NS_DRAWING}}}oneCellAnchor")
        from_element = ET.SubElement(anchor, f"{{{XML_NS_DRAWING}}}from")
        ET.SubElement(from_element, f"{{{XML_NS_DRAWING}}}col").text = str(col)
        ET.SubElement(from_element, f"{{{XML_NS_DRAWING}}}colOff").text = "0"
        ET.SubElement(from_element, f"{{{XML_NS_DRAWING}}}row").text = str(row)
        ET.SubElement(from_element, f"{{{XML_NS_DRAWING}}}rowOff").text = "0"
        ET.SubElement(
            anchor,
            f"{{{XML_NS_DRAWING}}}ext",
            cx=str(LOGO_WIDTH_EMU),
            cy=str(LOGO_HEIGHT_EMU),
        )
        self._append_picture_elements(anchor)
        ET.SubElement(anchor, f"{{{XML_NS_DRAWING}}}clientData")
        return anchor

    def _append_picture_elements(self, anchor: ET.Element) -> None:
        picture = ET.SubElement(anchor, f"{{{XML_NS_DRAWING}}}pic")
        nv_picture = ET.SubElement(picture, f"{{{XML_NS_DRAWING}}}nvPicPr")
        ET.SubElement(nv_picture, f"{{{XML_NS_DRAWING}}}cNvPr", id="1", name="InventoryBridge Logo")
        ET.SubElement(nv_picture, f"{{{XML_NS_DRAWING}}}cNvPicPr")
        blip_fill = ET.SubElement(picture, f"{{{XML_NS_DRAWING}}}blipFill")
        ET.SubElement(blip_fill, f"{{{XML_NS_A}}}blip", {f"{{{XML_NS_REL}}}embed": "rId1"})
        stretch = ET.SubElement(blip_fill, f"{{{XML_NS_A}}}stretch")
        ET.SubElement(stretch, f"{{{XML_NS_A}}}fillRect")
        shape_props = ET.SubElement(picture, f"{{{XML_NS_DRAWING}}}spPr")
        geometry = ET.SubElement(shape_props, f"{{{XML_NS_A}}}prstGeom", prst="rect")
        ET.SubElement(geometry, f"{{{XML_NS_A}}}avLst")

    def _insert_logo_into_sheet(self, export_path: Path, sheet_name: str, anchor: ET.Element) -> None:
        logo_path = self._logo_path()
        logo_bytes = logo_path.read_bytes()

        with zipfile.ZipFile(export_path, "r") as workbook_zip:
            sheet_path = self._sheet_xml_path(workbook_zip, sheet_name)
            if not sheet_path:
                return
            target_rels_path = self._sheet_rels_path(sheet_path)
            existing_names = set(workbook_zip.namelist())
            drawing_path = self._next_available_part(existing_names, "xl/drawings/drawing", ".xml")
            drawing_rels_path = drawing_path.rsplit("/", 1)[0] + "/_rels/" + drawing_path.rsplit("/", 1)[1] + ".rels"
            media_path = self._next_available_part(existing_names, "xl/media/image", ".png")
            sheet_relationship_id = self._next_relationship_id(
                workbook_zip.read(target_rels_path) if target_rels_path in existing_names else None
            )
            sheet_xml = self._attach_sheet_drawing(workbook_zip.read(sheet_path), drawing_relationship_id=sheet_relationship_id)
            sheet_rels_xml = self._attach_sheet_relationship(
                workbook_zip.read(target_rels_path) if target_rels_path in existing_names else None,
                relationship_id=sheet_relationship_id,
                target=self._relative_target(sheet_path, drawing_path),
                relationship_type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
            )
            drawing_xml = self._build_logo_drawing(anchor)
            drawing_rels_xml = self._build_relationships_xml(
                [
                    {
                        "Id": "rId1",
                        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                        "Target": self._relative_target(drawing_path, media_path),
                    }
                ]
            )
            content_types_xml = self._merge_image_content_types(
                workbook_zip.read("[Content_Types].xml"),
                {drawing_path: drawing_xml, media_path: logo_bytes},
            )

        with NamedTemporaryFile(delete=False, suffix=".xlsx", dir=export_path.parent) as temp_file:
            temp_path = Path(temp_file.name)

        try:
            with zipfile.ZipFile(export_path, "r") as old_zip, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as new_zip:
                for item in old_zip.infolist():
                    if item.filename == sheet_path:
                        new_zip.writestr(item, sheet_xml)
                    elif item.filename == target_rels_path:
                        new_zip.writestr(item, sheet_rels_xml)
                    elif item.filename == "[Content_Types].xml":
                        new_zip.writestr(item, content_types_xml)
                    else:
                        new_zip.writestr(item, old_zip.read(item.filename))

                if target_rels_path not in existing_names:
                    new_zip.writestr(target_rels_path, sheet_rels_xml)
                new_zip.writestr(drawing_path, drawing_xml)
                new_zip.writestr(drawing_rels_path, drawing_rels_xml)
                new_zip.writestr(media_path, logo_bytes)

            temp_path.replace(export_path)
        finally:
            if temp_path.exists():
                temp_path.unlink()

    def _attach_sheet_drawing(self, worksheet_xml: bytes, drawing_relationship_id: str) -> bytes:
        ET.register_namespace("", XML_NS_MAIN)
        ET.register_namespace("r", XML_NS_REL)
        root = ET.fromstring(worksheet_xml)
        drawing = root.find(f"{{{XML_NS_MAIN}}}drawing")
        if drawing is None:
            drawing = ET.Element(f"{{{XML_NS_MAIN}}}drawing")
            root.append(drawing)
        drawing.attrib[f"{{{XML_NS_REL}}}id"] = drawing_relationship_id
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def _attach_sheet_relationship(
        self,
        rels_xml: bytes | None,
        relationship_id: str,
        target: str,
        relationship_type: str,
    ) -> bytes:
        ET.register_namespace("", XML_NS_PKG)
        if rels_xml is None:
            root = ET.Element(f"{{{XML_NS_PKG}}}Relationships")
        else:
            root = ET.fromstring(rels_xml)
        for relationship in root.findall(f"{{{XML_NS_PKG}}}Relationship"):
            if relationship.attrib.get("Id") == relationship_id:
                relationship.attrib["Target"] = target
                relationship.attrib["Type"] = relationship_type
                break
        else:
            ET.SubElement(
                root,
                f"{{{XML_NS_PKG}}}Relationship",
                Id=relationship_id,
                Type=relationship_type,
                Target=target,
            )
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def _build_logo_drawing(self, anchor: ET.Element) -> bytes:
        ET.register_namespace("xdr", XML_NS_DRAWING)
        ET.register_namespace("a", XML_NS_A)
        ET.register_namespace("r", XML_NS_REL)
        root = ET.Element(f"{{{XML_NS_DRAWING}}}wsDr")
        anchor_copy = copy(anchor)
        blip = anchor_copy.find(f".//{{{XML_NS_A}}}blip")
        if blip is None:
            self._append_picture_elements(anchor_copy)
            ET.SubElement(anchor_copy, f"{{{XML_NS_DRAWING}}}clientData")
        else:
            blip.attrib[f"{{{XML_NS_REL}}}embed"] = "rId1"
        root.append(anchor_copy)
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def _build_relationships_xml(self, relationships: list[dict[str, str]]) -> bytes:
        ET.register_namespace("", XML_NS_PKG)
        root = ET.Element(f"{{{XML_NS_PKG}}}Relationships")
        for relationship in relationships:
            ET.SubElement(root, f"{{{XML_NS_PKG}}}Relationship", relationship)
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def _next_relationship_id(self, rels_xml: bytes | None) -> str:
        if rels_xml is None:
            return "rId1"
        root = ET.fromstring(rels_xml)
        highest = 0
        for relationship in root.findall(f"{{{XML_NS_PKG}}}Relationship"):
            match = re.fullmatch(r"rId(\d+)", relationship.attrib.get("Id", ""))
            if match is not None:
                highest = max(highest, int(match.group(1)))
        return f"rId{highest + 1}"

    def _resolve_relative_part(self, source_part: str, target: str) -> str:
        if target.startswith("/"):
            return target.lstrip("/")
        base_parts = source_part.split("/")[:-1]
        for segment in target.split("/"):
            if segment in {"", "."}:
                continue
            if segment == "..":
                if base_parts:
                    base_parts.pop()
                continue
            base_parts.append(segment)
        return "/".join(base_parts)

    def _relative_target(self, source_part: str, target_part: str) -> str:
        source_parts = source_part.split("/")[:-1]
        target_parts = target_part.split("/")
        while source_parts and target_parts and source_parts[0] == target_parts[0]:
            source_parts.pop(0)
            target_parts.pop(0)
        return "/".join([".."] * len(source_parts) + target_parts)

    def _next_available_part(self, existing_names: set[str], prefix: str, suffix: str) -> str:
        index = 1
        while f"{prefix}{index}{suffix}" in existing_names:
            index += 1
        return f"{prefix}{index}{suffix}"

    def _fallback_logo_anchor(self) -> str:
        if has_app_context():
            return str(current_app.config.get("LOGO_FALLBACK_ANCHOR", DEFAULT_LOGO_FALLBACK_ANCHOR))
        return DEFAULT_LOGO_FALLBACK_ANCHOR

    def _extract_drawing_element(self, worksheet_xml: bytes) -> ET.Element | None:
        root = ET.fromstring(worksheet_xml)
        drawing = root.find(f"{{{XML_NS_MAIN}}}drawing")
        return copy(drawing) if drawing is not None else None

    def _attach_drawing_element(self, worksheet_xml: bytes, drawing_element: ET.Element) -> bytes:
        ET.register_namespace("", XML_NS_MAIN)
        ET.register_namespace("r", XML_NS_REL)
        root = ET.fromstring(worksheet_xml)
        existing = root.find(f"{{{XML_NS_MAIN}}}drawing")
        if existing is not None:
            root.remove(existing)
        root.append(copy(drawing_element))
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def _merge_image_content_types(self, content_types_xml: bytes, copied_parts: dict[str, bytes]) -> bytes:
        namespace = "http://schemas.openxmlformats.org/package/2006/content-types"
        ET.register_namespace("", namespace)
        root = ET.fromstring(content_types_xml)
        existing_defaults = {
            element.attrib.get("Extension")
            for element in root.findall(f"{{{namespace}}}Default")
        }
        if "png" not in existing_defaults and any(part.lower().endswith(".png") for part in copied_parts):
            ET.SubElement(root, f"{{{namespace}}}Default", Extension="png", ContentType="image/png")

        existing_overrides = {
            element.attrib.get("PartName")
            for element in root.findall(f"{{{namespace}}}Override")
        }
        for part_name in copied_parts:
            if not part_name.startswith("xl/drawings/") or not part_name.endswith(".xml"):
                continue
            part = f"/{part_name}"
            if part not in existing_overrides:
                ET.SubElement(
                    root,
                    f"{{{namespace}}}Override",
                    PartName=part,
                    ContentType="application/vnd.openxmlformats-officedocument.drawing+xml",
                )
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def _coerce_excel_value(self, value: str) -> object:
        cleaned = value.strip()
        if cleaned == "":
            return None
        try:
            return int(cleaned)
        except ValueError:
            pass
        try:
            return float(cleaned.replace(",", "."))
        except ValueError:
            return cleaned

    def _verify_export(
        self,
        source_path: Path,
        export_path: Path,
        source_hash: str,
        source_sheet_names: list[str],
    ) -> None:
        if self._file_hash(source_path) != source_hash:
            raise ValueError("Original workbook changed during export; export was not accepted.")

        workbook = load_workbook(export_path, read_only=True, data_only=False)
        try:
            if not workbook.sheetnames:
                raise ValueError("Exported workbook has no worksheets.")
            missing_sheets = [sheet for sheet in source_sheet_names if sheet not in workbook.sheetnames]
            if missing_sheets:
                raise ValueError(f"Exported workbook is missing worksheets: {', '.join(missing_sheets)}")
        finally:
            workbook.close()

    def _verify_target_logo(self, export_path: Path, target_sheet: str) -> None:
        workbook = load_workbook(export_path, read_only=False, data_only=False)
        try:
            if not getattr(workbook[target_sheet], "_images", []):
                raise ValueError(f"Exported worksheet '{target_sheet}' does not contain the logo image.")
        finally:
            workbook.close()

    def _workbook_sheet_names(self, workbook_path: Path) -> list[str]:
        workbook = load_workbook(workbook_path, read_only=True, data_only=False)
        try:
            return list(workbook.sheetnames)
        finally:
            workbook.close()

    def _file_hash(self, path: Path) -> str:
        digest = hashlib.sha256()
        with path.open("rb") as file:
            for chunk in iter(lambda: file.read(1024 * 1024), b""):
                digest.update(chunk)
        return digest.hexdigest()
