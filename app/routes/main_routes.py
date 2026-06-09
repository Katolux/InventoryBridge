from flask import Blueprint, render_template

from app.services.network_access import build_tablet_connection


main_bp = Blueprint("main", __name__)


@main_bp.get("/")
def index():
    return render_template("index.html", tablet_connection=build_tablet_connection())
