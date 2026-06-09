from pathlib import Path

from flask import Blueprint, abort, current_app, redirect, render_template, send_file, url_for

from app.services.inventory_service import InventoryService


export_bp = Blueprint("export", __name__)


@export_bp.get("/")
def export_home():
    exports = InventoryService().list_exports()
    return render_template("report.html", exports=exports)


@export_bp.post("/<int:session_id>")
def export_workbook(session_id: int):
    export_path = InventoryService().export_session(
        session_id=session_id,
        export_folder=Path(current_app.config["EXPORT_FOLDER"]),
    )
    return redirect(url_for("inventory.inventory_session", session_id=session_id, exported=export_path.name))


@export_bp.get("/<int:session_id>/download")
def download_workbook(session_id: int):
    session = InventoryService().get_session(session_id)
    if session is None or not session.get("export_path"):
        abort(404)

    export_path = Path(session["export_path"])
    export_folder = Path(current_app.config["EXPORT_FOLDER"]).resolve()
    try:
        resolved_export = export_path.resolve()
    except OSError:
        abort(404)

    if not resolved_export.is_relative_to(export_folder) or not resolved_export.exists():
        abort(404)

    return send_file(resolved_export, as_attachment=True, download_name=resolved_export.name)
