"""Discover customer subcategories from the Tally creator folder structure."""

from __future__ import annotations

import os
from pathlib import Path
import re


DEFAULT_CUSTOMER_ROOT = Path(r"G:\Tally project input file\Tally creator")
PREVIOUS_DEFAULT_CUSTOMER_ROOT = Path(r"G:\Tally project input file\8-November-2026\8-November-2026")
CUSTOMER_CATEGORIES = {
    "10-RR Tyres": "Tyres & Batteries",
    "12-Carton Box": "Home Appliances & Electronics",
    "13-Sharptronics": "Home Appliances & Electronics",
    "19-Innovo Computers": "Computers & IT",
    "2-Sathiyanarayana Fuels": "Petroleum & Fuels",
    "14-Kiruba Pharmacy": "Pharmaceuticals & Medicals",
    "22-Natraj Medicals": "Pharmaceuticals & Medicals",
    "23-Jai Ganesh Pharma": "Pharmaceuticals & Medicals",
    "29-Ram Medicals": "Pharmaceuticals & Medicals",
    "4-Saravana Medical": "Pharmaceuticals & Medicals",
    "40-Senthur Medical": "Pharmaceuticals & Medicals",
    "6-Muthu Pharmacy": "Pharmaceuticals & Medicals",
    "41-Bagvathi Amman Agency": "Pumps & Electrical Motors",
    "42-Vinayaga Motor": "Pumps & Electrical Motors",
    "46-Kumar super steel": "Steel & Metal Products",
    "9-GP Technologies": "Computers & IT",
}
LEGACY_CUSTOMER_FOLDERS = {
    "Pharmaceuticals & Medicals": (
        ("Pranav Hospital", Path(r"C:\Users\PC\Downloads\pranavhospitaljuly26")),
    ),
}


def _app_data_directory() -> Path:
    local_app_data = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    return Path(os.environ.get("EXCEL_TALLY_USER_DATA", local_app_data / "ExcelForTally"))


def customer_root() -> Path:
    configured = _app_data_directory() / "customer_root.txt"
    try:
        saved = Path(configured.read_text(encoding="utf-8").strip())
        if saved.is_dir():
            try:
                if saved.resolve() != PREVIOUS_DEFAULT_CUSTOMER_ROOT.resolve():
                    return saved
            except OSError:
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


def _has_customer_inputs(path: Path) -> bool:
    input_root = path / "01 - Input Files"
    if not input_root.is_dir():
        return False
    ignored_parts = ("archive", "supporting documents")
    return any(
        item.is_file()
        and item.suffix.casefold() in {".xls", ".xlsx", ".csv"}
        and not any(part in item.as_posix().casefold() for part in ignored_parts)
        for item in input_root.rglob("*")
    )


def _has_tally_output_template(path: Path) -> bool:
    output_root = path / "02 - Tally Output Files"
    return output_root.is_dir() and any(
        item.is_file() and item.suffix.casefold() == ".xlsx"
        for item in output_root.rglob("*.xlsx")
    )


def customer_folders(root: Path, category: str) -> list[tuple[str, Path]]:
    category_directory = root / category
    customers = []
    if category_directory.is_dir():
        customers.extend(
            (display_customer_name(path.name), path)
            for path in category_directory.iterdir()
            if path.is_dir() and _has_customer_inputs(path) and _has_tally_output_template(path)
        )
    else:
        customers.extend(
            (display_customer_name(path.name), path)
            for path in root.iterdir()
            if path.is_dir()
            and CUSTOMER_CATEGORIES.get(path.name) == category
            and _has_customer_inputs(path)
            and _has_tally_output_template(path)
        )
    customers.extend((name, path) for name, path in LEGACY_CUSTOMER_FOLDERS.get(category, ()) if path.is_dir())
    unique_customers = {name.casefold(): (name, path) for name, path in customers}
    return sorted(unique_customers.values(), key=lambda item: item[0].casefold())
