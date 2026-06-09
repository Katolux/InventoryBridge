from flask import Flask, current_app, request, session

from app.database import init_db
from app.runtime_paths import resource_root, runtime_root
from app.routes.export_routes import export_bp
from app.routes.inventory_routes import inventory_bp
from app.routes.main_routes import main_bp
from app.routes.upload_routes import upload_bp
from app.translations import translate


def create_app(config_object: object | None = None) -> Flask:
    writable_root = runtime_root()
    bundled_root = resource_root()
    instance_path = writable_root / "instance"
    app = Flask(__name__, instance_path=str(instance_path), instance_relative_config=True)

    app.config.from_mapping(
        SECRET_KEY="dev",
        DATABASE=str(instance_path / "inventory.sqlite3"),
        UPLOAD_FOLDER=str(writable_root / "data" / "uploads"),
        EXPORT_FOLDER=str(writable_root / "data" / "exports"),
        WORKING_FOLDER=str(writable_root / "data" / "working"),
        RESOURCE_ROOT=str(bundled_root),
        LOGO_FALLBACK_ANCHOR="A317",
        DEFAULT_LANGUAGE="de",
    )

    if config_object is not None:
        app.config.from_object(config_object)

    init_db(app)
    register_template_helpers(app)
    register_blueprints(app)

    return app


def register_blueprints(app: Flask) -> None:
    app.register_blueprint(main_bp)
    app.register_blueprint(upload_bp, url_prefix="/upload")
    app.register_blueprint(inventory_bp, url_prefix="/inventory")
    app.register_blueprint(export_bp, url_prefix="/export")


def register_template_helpers(app: Flask) -> None:
    @app.before_request
    def remember_locale() -> None:
        language = request.args.get("lang")
        if language in {"en", "de"}:
            session["ui_locale"] = language

    @app.context_processor
    def inject_translations() -> dict:
        locale = session.get("ui_locale", current_app.config["DEFAULT_LANGUAGE"])
        return {"t": lambda key: translate(key, locale), "ui_locale": locale}
