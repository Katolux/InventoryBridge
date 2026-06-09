import hashlib
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from app import create_app
from app.database import get_db
from app.routes import main_routes
from app.services.excel_writer import TITLE_TEXT, ExcelWriter
from app.services.inventory_service import InventoryService


class TestConfig:
    TESTING = True
    SECRET_KEY = "test"


def make_app(tmp_path: Path):
    class Config(TestConfig):
        DATABASE = str(tmp_path / "inventory.sqlite3")
        UPLOAD_FOLDER = str(tmp_path / "uploads")
        EXPORT_FOLDER = str(tmp_path / "exports")
        WORKING_FOLDER = str(tmp_path / "working")

    return create_app(Config)


def file_hash(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file:
        for chunk in iter(lambda: file.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def session_id_from_location(location: str) -> int:
    match = re.search(r"/inventory/(\d+)/", location)
    assert match, location
    return int(match.group(1))


def sheet_logo_anchor(path: Path, sheet_name: str) -> tuple[str, dict[str, str], dict[str, str] | None]:
    namespaces = {
        "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "pkg": "http://schemas.openxmlformats.org/package/2006/relationships",
        "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    }
    with ZipFile(path) as workbook_zip:
        workbook_root = ET.fromstring(workbook_zip.read("xl/workbook.xml"))
        rels_root = ET.fromstring(workbook_zip.read("xl/_rels/workbook.xml.rels"))
        workbook_rels = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_root.findall("pkg:Relationship", namespaces)
        }
        sheet_path = None
        for sheet in workbook_root.findall("main:sheets/main:sheet", namespaces):
            if sheet.attrib["name"] != sheet_name:
                continue
            rel_id = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = workbook_rels[rel_id].lstrip("/")
            sheet_path = target if target.startswith("xl/") else f"xl/{target}"
            break
        assert sheet_path is not None

        sheet_root = ET.fromstring(workbook_zip.read(sheet_path))
        drawing = sheet_root.find("main:drawing", namespaces)
        assert drawing is not None
        drawing_rel_id = drawing.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]

        sheet_rels_path = sheet_path.rsplit("/", 1)[0] + "/_rels/" + sheet_path.rsplit("/", 1)[1] + ".rels"
        sheet_rels_root = ET.fromstring(workbook_zip.read(sheet_rels_path))
        drawing_target = None
        for rel in sheet_rels_root.findall("pkg:Relationship", namespaces):
            if rel.attrib["Id"] == drawing_rel_id:
                drawing_target = rel.attrib["Target"]
                break
        assert drawing_target is not None

        if drawing_target.startswith("/"):
            drawing_path = drawing_target.lstrip("/")
        else:
            drawing_parts = sheet_path.split("/")[:-1]
            for segment in drawing_target.split("/"):
                if segment in {"", "."}:
                    continue
                if segment == "..":
                    drawing_parts.pop()
                else:
                    drawing_parts.append(segment)
            drawing_path = "/".join(drawing_parts)
        drawing_root = ET.fromstring(workbook_zip.read(drawing_path))
        anchor = next(iter(drawing_root))
        from_node = anchor.find("xdr:from", namespaces)
        ext_node = anchor.find("xdr:ext", namespaces)
        to_node = anchor.find("xdr:to", namespaces)
        from_values = {child.tag.split("}", 1)[1]: child.text for child in from_node} if from_node is not None else {}
        ext_values = dict(ext_node.attrib) if ext_node is not None else None
        to_values = {child.tag.split("}", 1)[1]: child.text for child in to_node} if to_node is not None else None
        return anchor.tag.split("}", 1)[1], from_values, ext_values or to_values


def test_existing_inventory_export_reopens_and_keeps_original_workbook_unchanged(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    response = client.post("/upload/sample")
    assert response.status_code == 302
    session_id = session_id_from_location(response.headers["Location"])

    response = client.post(
        f"/inventory/{session_id}/sheet",
        data={"inventory_mode": "existing", "sheet_name": "2025", "target_year": "", "export_name_suffix": ""},
    )
    assert response.status_code == 302

    with app.app_context():
        service = InventoryService()
        session = service.get_session(session_id)
        rows = service.get_inventory_rows(session_id)
        first_row = rows[0]
        source_path = Path(session["upload_path"])
        source_hash_before = file_hash(source_path)
        original_value = first_row["original_quantity"]

    inventory_page = client.get(f"/inventory/{session_id}")
    assert inventory_page.status_code == 200
    assert f'name="quantity_{first_row["id"]}" value="{original_value}"'.encode() in inventory_page.data

    changed_quantity = "123"
    response = client.post(
        f"/inventory/{session_id}/quantities",
        data={f"quantity_{first_row['id']}": changed_quantity},
    )
    assert response.status_code == 302

    response = client.post(f"/export/{session_id}")
    assert response.status_code == 302

    with app.app_context():
        session = InventoryService().get_session(session_id)
        export_path = Path(session["export_path"])

    workbook = load_workbook(export_path, read_only=True, data_only=False)
    try:
        assert workbook.sheetnames == ["2023", "2024", "2025"]
        assert workbook["2025"]["A3"].value == "Per 31.12.2025"
        exported_cell = workbook["2025"][f"{first_row['quantity_column']}{first_row['row_number']}"].value
        assert exported_cell == int(changed_quantity)
    finally:
        workbook.close()

    original_workbook = load_workbook(source_path, read_only=True, data_only=False)
    try:
        original_cell = original_workbook["2025"][f"{first_row['quantity_column']}{first_row['row_number']}"].value
        assert str(original_cell) == str(original_value)
    finally:
        original_workbook.close()

    assert file_hash(source_path) == source_hash_before

    reports_page = client.get("/export/")
    assert reports_page.status_code == 200
    assert export_path.name.encode() in reports_page.data
    assert f"/export/{session_id}/download".encode() in reports_page.data


def test_new_year_quantities_start_blank_and_new_items_sort_first(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    response = client.post("/upload/sample")
    assert response.status_code == 302
    session_id = session_id_from_location(response.headers["Location"])

    response = client.post(
        f"/inventory/{session_id}/sheet",
        data={"inventory_mode": "new_year", "sheet_name": "2025", "target_year": "2026", "export_name_suffix": ""},
    )
    assert response.status_code == 302

    with app.app_context():
        service = InventoryService()
        rows = service.get_inventory_rows(session_id)
        assert rows
        assert rows[0]["original_quantity"] != ""
        assert all(row["current_quantity"] == "" for row in rows if not row["is_new"])

    response = client.post(
        f"/inventory/{session_id}/items",
        data={"item": "Top item", "supplier": "", "unit": "pc", "quantity": "7", "price": "2"},
    )
    assert response.status_code == 302

    with app.app_context():
        rows = InventoryService().get_inventory_rows(session_id)
        assert rows[0]["item"] == "Top item"
        assert rows[0]["is_new"] == 1


def test_new_year_template_quantities_do_not_render_as_current_counts(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    response = client.post("/upload/sample")
    assert response.status_code == 302
    session_id = session_id_from_location(response.headers["Location"])

    response = client.post(
        f"/inventory/{session_id}/sheet",
        data={"inventory_mode": "new_year", "sheet_name": "2025", "target_year": "2026", "export_name_suffix": ""},
    )
    assert response.status_code == 302

    with app.app_context():
        service = InventoryService()
        first_row = service.get_inventory_rows(session_id)[0]
        original_value = first_row["original_quantity"]
        get_db().execute(
            """
            UPDATE inventory_rows
            SET current_quantity = original_quantity
            WHERE session_id = ? AND id = ?
            """,
            (session_id, first_row["id"]),
        )
        get_db().commit()

    inventory_page = client.get(f"/inventory/{session_id}")
    assert inventory_page.status_code == 200
    assert f'name="quantity_{first_row["id"]}" value=""'.encode() in inventory_page.data
    assert f'name="quantity_{first_row["id"]}" value="{original_value}"'.encode() not in inventory_page.data


def test_saved_session_appears_in_resume_list(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    response = client.post("/upload/sample")
    assert response.status_code == 302
    session_id = session_id_from_location(response.headers["Location"])

    response = client.post(
        f"/inventory/{session_id}/sheet",
        data={"inventory_mode": "existing", "sheet_name": "2025", "target_year": "", "export_name_suffix": ""},
    )
    assert response.status_code == 302

    with app.app_context():
        first_row = InventoryService().get_inventory_rows(session_id)[0]

    response = client.post(
        f"/inventory/{session_id}/quantities",
        data={f"quantity_{first_row['id']}": "123"},
    )
    assert response.status_code == 302

    resume_page = client.get("/inventory/?lang=en")
    assert resume_page.status_code == 200
    assert b"Active inventory sessions" in resume_page.data
    assert f"/inventory/{session_id}".encode() in resume_page.data
    assert f"Session #{session_id}".encode() in resume_page.data
    assert b"Inventar 2025" in resume_page.data
    assert b"Original file:" in resume_page.data
    assert b"demo_inventory.xlsx" in resume_page.data
    assert b"In progress" in resume_page.data


def test_new_year_session_display_name_uses_target_and_suffix(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    response = client.post("/upload/sample")
    session_id = session_id_from_location(response.headers["Location"])
    response = client.post(
        f"/inventory/{session_id}/sheet",
        data={
            "inventory_mode": "new_year",
            "sheet_name": "2025",
            "target_year": "2026",
            "export_name_suffix": "test",
        },
    )
    assert response.status_code == 302

    with app.app_context():
        session = InventoryService().get_session(session_id)
        assert session["session_display_name"] == "2026 test"

    resume_page = client.get("/inventory/?lang=en")
    assert b"2026 test" in resume_page.data
    assert b"Year / sheet: 2026" in resume_page.data


def test_existing_session_without_display_name_uses_safe_fallback(tmp_path):
    app = make_app(tmp_path)
    with app.app_context():
        session_id = InventoryService().create_session("demo_inventory.xlsx", str(tmp_path / "source.xlsx"))
        get_db().execute(
            """
            UPDATE inventory_sessions
            SET selected_sheet = '2024', target_sheet = '2024', session_display_name = NULL
            WHERE id = ?
            """,
            (session_id,),
        )
        get_db().commit()
        session = InventoryService().get_session(session_id)

    assert session["session_display_name"] == "Inventar 2024"


def test_german_is_default_and_english_switch_persists(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    default_page = client.get("/")
    assert default_page.status_code == 200
    assert b'<html lang="de">' in default_page.data
    assert b"Arbeitsmappe hochladen" in default_page.data
    assert b'<option value="de" selected>Deutsch</option>' in default_page.data

    english_page = client.get("/?lang=en")
    assert english_page.status_code == 200
    assert b'<html lang="en">' in english_page.data
    assert b"Upload workbook" in english_page.data

    upload_page = client.get("/upload/")
    assert upload_page.status_code == 200
    assert b'<html lang="en">' in upload_page.data
    assert b"Upload Workbook" in upload_page.data


def test_inventory_numeric_inputs_and_footer(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    response = client.post("/upload/sample")
    session_id = session_id_from_location(response.headers["Location"])
    response = client.post(
        f"/inventory/{session_id}/sheet",
        data={"inventory_mode": "existing", "sheet_name": "2025", "target_year": "", "export_name_suffix": ""},
    )
    assert response.status_code == 302

    inventory_page = client.get(f"/inventory/{session_id}")
    assert inventory_page.status_code == 200
    assert b'type="number" inputmode="decimal" step="0.01"' in inventory_page.data
    assert inventory_page.data.count(b'type="number" inputmode="decimal" step="0.01"') >= 4
    assert b"Inventar App &middot; Entwickelt von Alfonso Gomez-Jordana &middot; 2026" in inventory_page.data


def test_home_page_shows_lan_url_and_qr_code(tmp_path, monkeypatch):
    app = make_app(tmp_path)
    client = app.test_client()
    monkeypatch.setattr(
        main_routes,
        "build_tablet_connection",
        lambda: {
            "url": "http://192.168.1.25:5000",
            "qr_data_uri": "data:image/png;base64,TEST",
        },
    )

    page = client.get("/")
    assert page.status_code == 200
    assert b"Tablet / Handy Verbindung" in page.data
    assert b"http://192.168.1.25:5000" in page.data
    assert b"data:image/png;base64,TEST" in page.data
    assert "Tablet und Laptop müssen sich im selben Netzwerk befinden.".encode() in page.data


def test_home_page_hides_qr_when_lan_address_is_unavailable(tmp_path, monkeypatch):
    app = make_app(tmp_path)
    client = app.test_client()
    monkeypatch.setattr(
        main_routes,
        "build_tablet_connection",
        lambda: {"url": None, "qr_data_uri": None},
    )

    page = client.get("/")
    assert "Keine geeignete lokale Netzwerkadresse gefunden.".encode() in page.data
    assert b'class="tablet-qr"' not in page.data


def test_new_year_blank_quantities_export_as_zero_and_report_lists_export(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    response = client.post("/upload/sample")
    assert response.status_code == 302
    session_id = session_id_from_location(response.headers["Location"])

    response = client.post(
        f"/inventory/{session_id}/sheet",
        data={"inventory_mode": "new_year", "sheet_name": "2025", "target_year": "2026", "export_name_suffix": ""},
    )
    assert response.status_code == 302

    with app.app_context():
        service = InventoryService()
        session = service.get_session(session_id)
        first_row = service.get_inventory_rows(session_id)[0]
        source_path = Path(session["upload_path"])
        source_hash_before = file_hash(source_path)

    response = client.post(
        f"/inventory/{session_id}/items",
        data={"item": "Blank added item", "supplier": "", "unit": "pc", "quantity": "", "price": "2"},
    )
    assert response.status_code == 302

    response = client.post(f"/export/{session_id}")
    assert response.status_code == 302

    with app.app_context():
        session = InventoryService().get_session(session_id)
        export_path = Path(session["export_path"])

    assert export_path.exists()
    workbook = load_workbook(export_path, read_only=True, data_only=False)
    try:
        assert workbook.sheetnames == ["2023", "2024", "2025", "2026"]
        assert workbook["2026"]["A3"].value == "Per 31.12.2026"
        exported_cell = workbook["2026"][f"{first_row['quantity_column']}{first_row['row_number']}"].value
        assert exported_cell == 0
        added_item_quantity = None
        for row in workbook["2026"].iter_rows():
            if row[0].value == "Blank added item":
                added_item_quantity = row[3].value
                break
        assert added_item_quantity == 0
    finally:
        workbook.close()

    assert file_hash(source_path) == source_hash_before

    reports_page = client.get("/export/")
    assert reports_page.status_code == 200
    assert export_path.name.encode() in reports_page.data
    assert f"/export/{session_id}/download".encode() in reports_page.data


def test_new_year_export_reuses_template_logo_anchor(tmp_path):
    app = make_app(tmp_path)
    client = app.test_client()

    response = client.post("/upload/sample")
    assert response.status_code == 302
    session_id = session_id_from_location(response.headers["Location"])

    response = client.post(
        f"/inventory/{session_id}/sheet",
        data={"inventory_mode": "new_year", "sheet_name": "2025", "target_year": "2026", "export_name_suffix": ""},
    )
    assert response.status_code == 302

    response = client.post(f"/export/{session_id}")
    assert response.status_code == 302

    with app.app_context():
        session = InventoryService().get_session(session_id)
        export_path = Path(session["export_path"])
        source_path = Path(session["upload_path"])

    source_anchor = sheet_logo_anchor(source_path, "2025")
    export_anchor = sheet_logo_anchor(export_path, "2026")
    assert export_anchor == source_anchor

    workbook = load_workbook(export_path, read_only=False, data_only=False)
    try:
        images = workbook["2026"]._images
        assert len(images) == 1
        assert hashlib.sha256(images[0]._data()).hexdigest() == hashlib.sha256(
            (Path("app") / "static" / "images" / "logo.png").read_bytes()
        ).hexdigest()
    finally:
        workbook.close()


def test_new_year_export_places_logo_above_detected_title_when_template_has_no_image(tmp_path):
    source_path = tmp_path / "title_only.xlsx"
    export_path = tmp_path / "title_only_export.xlsx"

    workbook = Workbook()
    try:
        worksheet = workbook.active
        worksheet.title = "2025"
        worksheet["A20"] = f"{TITLE_TEXT} 2025 per 02.01.2025"
        worksheet["A1"] = "Header"
        worksheet["D5"] = 12
        workbook.save(source_path)
    finally:
        workbook.close()

    ExcelWriter().create_updated_copy(
        source_path=source_path,
        export_path=export_path,
        source_sheet="2025",
        target_sheet="2026",
        inventory_mode="new_year",
        rows=[],
    )

    anchor_type, from_values, extent = sheet_logo_anchor(export_path, "2026")
    assert anchor_type == "oneCellAnchor"
    assert from_values["col"] == "0"
    assert from_values["row"] == "16"
    assert extent == {"cx": "2600325", "cy": "2038350"}

    workbook = load_workbook(export_path, read_only=False, data_only=False)
    try:
        assert len(workbook["2026"]._images) == 1
    finally:
        workbook.close()
