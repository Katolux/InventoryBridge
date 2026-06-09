import logging
import os
import threading
import webbrowser
from pathlib import Path

from waitress import serve

from app import create_app
from app.runtime_paths import runtime_root


HOST = "0.0.0.0"
PORT = 5000
LOCAL_URL = f"http://127.0.0.1:{PORT}"


def configure_logging() -> Path:
    log_path = runtime_root() / "data" / "inventorybridge.log"
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=log_path,
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )
    return log_path


def open_browser() -> None:
    if os.environ.get("INVENTORYBRIDGE_NO_BROWSER") != "1":
        webbrowser.open(LOCAL_URL)


def main() -> None:
    log_path = configure_logging()
    try:
        app = create_app()
        threading.Timer(1.0, open_browser).start()
        logging.info("InventoryBridge starting at %s", LOCAL_URL)
        serve(app, host=HOST, port=PORT, threads=6)
    except Exception:
        logging.exception("InventoryBridge could not start. Log: %s", log_path)
        raise


if __name__ == "__main__":
    main()
