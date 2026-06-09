from pathlib import Path

from flask import Blueprint, current_app, redirect, render_template, request, url_for

from app.services.inventory_service import InventoryService


inventory_bp = Blueprint("inventory", __name__)


@inventory_bp.get("/")
def inventory_home():
    sessions = InventoryService().list_sessions()
    active_statuses = {"created", "sheet_selected", "editing", "saved", "in_progress"}
    active_sessions = [session for session in sessions if session.get("status") in active_statuses]
    other_sessions = [session for session in sessions if session.get("status") not in active_statuses]
    return render_template(
        "inventory.html",
        session=None,
        sessions=sessions,
        active_sessions=active_sessions,
        other_sessions=other_sessions,
    )


@inventory_bp.get("/<int:session_id>")
def inventory_session(session_id: int):
    service = InventoryService()
    session = service.get_session(session_id)
    if session is None:
        return render_template("inventory.html", error="Inventory session was not found."), 404
    if not session.get("selected_sheet"):
        return redirect(url_for("inventory.select_sheet", session_id=session_id))

    rows = service.get_inventory_rows(session_id)
    section_names = list(dict.fromkeys(row["section_name"] for row in rows))
    sections = [{"section_name": section_name} for section_name in section_names]
    return render_template("inventory.html", session=session, rows=rows, sections=sections)


@inventory_bp.route("/<int:session_id>/sheet", methods=["GET", "POST"])
def select_sheet(session_id: int):
    service = InventoryService()
    session = service.get_session(session_id)
    if session is None:
        return render_template("inventory.html", error="Inventory session was not found."), 404

    if request.method == "POST":
        try:
            service.select_sheet(
                session_id=session_id,
                sheet_name=request.form["sheet_name"],
                export_name_suffix=request.form.get("export_name_suffix", ""),
                inventory_mode=request.form.get("inventory_mode", "existing"),
                target_year=request.form.get("target_year", ""),
            )
        except ValueError as error:
            sheets = service.list_year_sheets(session_id)
            return render_template("select_sheet.html", session=session, sheets=sheets, error=str(error)), 400
        return redirect(url_for("inventory.inventory_session", session_id=session_id))

    sheets = service.list_year_sheets(session_id)
    return render_template("select_sheet.html", session=session, sheets=sheets)


@inventory_bp.post("/<int:session_id>/quantity/<int:row_number>")
def update_quantity(session_id: int, row_number: int):
    try:
        InventoryService().save_quantity(session_id, row_number, request.form.get("quantity", ""))
    except ValueError as error:
        session = InventoryService().get_session(session_id)
        return render_template("inventory.html", session=session, error=str(error)), 400
    return redirect(url_for("inventory.inventory_session", session_id=session_id, saved=row_number))


@inventory_bp.post("/<int:session_id>/quantities")
def update_quantities(session_id: int):
    quantities = {
        key: value
        for key, value in request.form.items()
        if key.startswith("quantity_") or key.startswith("price_")
    }
    try:
        saved_count = InventoryService().save_quantities(session_id, quantities)
    except ValueError as error:
        session = InventoryService().get_session(session_id)
        return render_template("inventory.html", session=session, error=str(error)), 400
    return redirect(url_for("inventory.inventory_session", session_id=session_id, saved_count=saved_count))


@inventory_bp.post("/<int:session_id>/items")
def add_new_item(session_id: int):
    try:
        InventoryService().add_new_item(
            session_id=session_id,
            item=request.form.get("item", ""),
            supplier=request.form.get("supplier", ""),
            unit=request.form.get("unit", ""),
            quantity=request.form.get("quantity", ""),
            price=request.form.get("price", ""),
        )
    except ValueError as error:
        service = InventoryService()
        session = service.get_session(session_id)
        rows = service.get_inventory_rows(session_id) if session else []
        sections = [{"section_name": name} for name in dict.fromkeys(row["section_name"] for row in rows)]
        return render_template("inventory.html", session=session, rows=rows, sections=sections, error=str(error)), 400
    return redirect(url_for("inventory.inventory_session", session_id=session_id, added=1))


@inventory_bp.post("/<int:session_id>/delete")
def delete_session(session_id: int):
    try:
        InventoryService().delete_session(
            session_id=session_id,
            working_folder=Path(current_app.config["WORKING_FOLDER"]),
        )
    except ValueError:
        pass
    return redirect(url_for("inventory.inventory_home", deleted=1))
