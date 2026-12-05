"""Tests for magic-byte Excel ingestion, formula fallbacks, and validation."""

from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace

import openpyxl
import pytest

from catalog_updater.ingestion import (
    detect_excel_format,
    load_farmer_extract,
    load_product_catalog,
)


def _create_farmer_workbook(path: Path, rows: list[list[object]]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Product Orders"
    ws.append(
        [
            "Product name",
            "Product Category",
            "Ordered Quantity",
            "Delivered Qnty",
            "Unit",
            "Cost Price",
            "Pack Size",
            "Count of Pack",
            "Sale Price",
            "MRP",
        ]
    )
    for row in rows:
        ws.append(row)
    wb.save(path)
    wb.close()


def test_detect_excel_format_magic_bytes(tmp_path: Path) -> None:
    ooxml_misnamed = tmp_path / "misnamed.xls"
    _create_farmer_workbook(ooxml_misnamed, [["Palak", "Leafy Vegetables", 5, 5, "Bundle", 20, 1, 5, 29, 30]])
    assert detect_excel_format(ooxml_misnamed) == "ooxml"

    bad_file = tmp_path / "corrupt.xls"
    bad_file.write_bytes(b"NOT_EXCEL_CONTENT")
    with pytest.raises(ValueError, match="Unsupported file format"):
        detect_excel_format(bad_file)

    with pytest.raises(FileNotFoundError):
        detect_excel_format(tmp_path / "missing.xls")


def test_biff_reader_dispatch(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    biff_file = tmp_path / "legacy.xls"
    biff_file.write_bytes(b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1dummy")
    assert detect_excel_format(biff_file) == "biff"

    fake_rows = [
        [
            "Product name",
            "Product Category",
            "Ordered Quantity",
            "Delivered Qnty",
            "Unit",
            "Cost Price",
            "Pack Size",
            "Count of Pack",
            "Sale Price",
            "MRP",
        ],
        ["Palak", "Leafy Vegetables", 10, 10, "Bundle", 20, 1, 10, 29, 30],
    ]

    class FakeSheet:
        nrows = len(fake_rows)
        ncols = len(fake_rows[0])

        def cell_value(self, r: int, c: int) -> object:
            return fake_rows[r][c]

    class FakeBook:
        def sheet_names(self) -> list[str]:
            return ["Product Orders"]

        def sheet_by_name(self, name: str) -> FakeSheet:
            return FakeSheet()

    monkeypatch.setattr("catalog_updater.ingestion.xlrd.open_workbook", lambda filename: FakeBook())
    items, issues = load_farmer_extract(biff_file)
    assert len(items) == 1
    assert items[0].product_name == "Palak"
    assert issues == []


def test_formula_count_of_pack_fallback_and_bad_rows(tmp_path: Path) -> None:
    farmer_path = tmp_path / "farmer.xls"
    _create_farmer_workbook(
        farmer_path,
        [
            # Formula written by openpyxl has no cached value when read with data_only=True
            ["Yellow Capsicum", "Vegetables", 2, 2, "kg", 150, 0.25, "=D2/G2", 55, 55],
            # Completely blank row
            [None, None, None, None, None, None, None, None, None, None],
            # Negative price row should be skipped with ERROR issue
            ["Bad Item", "Vegetables", 1, 1, "kg", 10, 1, 1, -5, 10],
            # Non-numeric Sale Price should be skipped with ERROR issue
            ["Bad Numeric", "Vegetables", 1, 1, "kg", 10, 1, 1, "N/A", 10],
        ],
    )

    items, issues = load_farmer_extract(farmer_path)
    assert len(items) == 1
    assert items[0].count_of_pack == 8.0
    assert items[0].count_of_pack_computed is True

    codes = {iss.code for iss in issues}
    assert {"COUNT_OF_PACK_COMPUTED", "EMPTY_ROW_SKIPPED", "NEGATIVE_VALUE", "INVALID_REQUIRED_NUMERIC"} <= codes


def test_real_catalog_blank_rows_and_duplicate_warnings() -> None:
    skus, issues = load_product_catalog(Path("data/input/Product Details XL.xls"))
    assert len(skus) == 814
    empty_rows = [iss.row_number for iss in issues if iss.code == "EMPTY_ROW_SKIPPED"]
    assert empty_rows == [816, 817, 818]
    assert any(iss.code == "DUPLICATE_PRODUCT_ID" for iss in issues)
    assert any(iss.code == "DUPLICATE_ITEM_CODE" for iss in issues)
