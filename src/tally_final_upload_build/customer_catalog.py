"""Discover customer subcategories from the Tally creator folder structure."""

from __future__ import annotations

import os
from pathlib import Path
import re


DEFAULT_CUSTOMER_ROOT = Path(r"G:\Tally project input file\8-November-2026\8-November-2026")


def _app_data_directory() -> Path:
    local_app_data = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    return Path(os.environ.get("EXCEL_TALLY_USER_DATA", local_app_data / "ExcelForTally"))


def customer_root() -> Path:
    configured = _app_data_directory() / "customer_root.txt"
    try:
        saved = Path(configured.read_text(encoding="utf-8").strip())
        if saved.is_dir():
            return saved
    except OSError:
        pass
    return Path(os.environ.get("TALLY_CUSTOMER_ROOT", DEFAULT_CUSTOMER_ROOT))


def save_customer_root(path: Path) -> None:
    config = _app_data_directory() / "customer_root.txt"
    config.parent.mkdir(parents=True, exist_ok=True)
    config.write_text(str(path.resolve()), encoding="utf-8")


def display_customer_name(folder_name: str) -> str:
    """Remove the numeric folder prefix and punctuation from the customer label."""
    name = re.sub(r"^\s*\d+\s*[-_.\u2013\u2014]+\s*", "", folder_name)
    name = re.sub(r"\d+", " ", name)
    name = re.sub(r"[^A-Za-z\s]+", " ", name)
    return " ".join(name.split())


def customer_folders(root: Path, category: str) -> list[tuple[str, Path]]:
    category_directory = root / category
    if not category_directory.is_dir():
        return []
    customers = [
        (display_customer_name(path.name), path)
        for path in category_directory.iterdir()
        if path.is_dir()
    ]
    return sorted(customers, key=lambda item: item[0].casefold())
