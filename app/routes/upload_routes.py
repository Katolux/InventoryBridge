from pathlib import Path

from flask import Blueprint, current_app, redirect, render_template, request, url_for

from app.services.inventory_service import InventoryService


upload_bp = Blueprint("upload", __name__)


@upload_bp.get("/")
def upload_form():
    return render_template("upload.html")


@upload_bp.post("/")
def upload_workbook():
    workbook = request.files.get("workbook")
    if workbook is None or not workbook.filename:
        return render_template("upload.html", error="Please choose an Excel workbook."), 400

    session_id = InventoryService().create_session_from_upload(
        workbook=workbook,
        upload_folder=Path(current_app.config["UPLOAD_FOLDER"]),
    )
    return redirect(url_for("inventory.select_sheet", session_id=session_id))


@upload_bp.post("/sample")
def use_sample_workbook():
    sample_path = Path(current_app.config["RESOURCE_ROOT"]) / "samples" / "demo_inventory.xlsx"
    session_id = InventoryService().create_session_from_sample(
        sample_path=sample_path,
        upload_folder=Path(current_app.config["UPLOAD_FOLDER"]),
    )
    return redirect(url_for("inventory.select_sheet", session_id=session_id))
