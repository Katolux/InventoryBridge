import os
import sys
from pathlib import Path


def resource_root() -> Path:
    """Return the source/bundle directory containing packaged app resources."""
    bundle_root = getattr(sys, "_MEIPASS", None)
    if bundle_root:
        return Path(bundle_root)
    return Path(__file__).resolve().parent.parent


def runtime_root() -> Path:
    """Return the writable directory used for persistent application data."""
    configured_root = os.environ.get("INVENTORYBRIDGE_HOME")
    if configured_root:
        return Path(configured_root).expanduser().resolve()
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent
