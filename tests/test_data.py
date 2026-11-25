from pathlib import Path

import pytest

from src.data import load_database, to_number
from src.validate import validate

ROOT = Path(__file__).resolve().parents[1]
FILES = [ROOT / "data" / "materials_database.xlsx", ROOT / "data" / "demo" / "demo_database.xlsx"]


@pytest.mark.parametrize("path", FILES, ids=lambda p: p.name)
def test_workbook_loads_without_errors(path):
    db = load_database(path)
    issues = validate(db)
    assert (issues["Level"] == "error").sum() == 0, issues.to_string()


def test_v1_workbook_is_still_readable():
    """The original Spanish-column template must keep loading."""
    db = load_database(ROOT / "docs" / "Base_datos_original_v1.xlsx")
    assert len(db["Materials"]) == 3
    assert set(db["Blends"]["Total_wt_pct"]) == {100}
    # names in v1 Blends are resolved to Material IDs
    assert db["Blends"]["Material_1_ID"].iloc[0].startswith("M")


def test_demo_blends_add_to_100():
    db = load_database(FILES[1])
    assert (db["Blends"]["Total_wt_pct"].round(3) == 100).all()


@pytest.mark.parametrize("raw,expected", [("3mm ", 3.0), ("4,4", 4.4), (7, 7.0)])
def test_to_number(raw, expected):
    assert to_number(raw) == expected


def test_to_number_na():
    assert to_number("N/A") != to_number("N/A")  # NaN


def test_app_imports():
    import app  # noqa: F401
