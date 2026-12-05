"""Tests for safe in-place Excel updates, stock modes, and diff verification."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from catalog_updater.models import CatalogSKU, FarmerItem, MatchDecision, MatchResult, StockMode
from catalog_updater.updater import apply_catalog_updates, verify_cell_diffs


def _create_catalog_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Products"
    ws.append(
        [
            "product_id",
            "parent_product_name",
            "child_product_name",
            "item_code",
            "price",
            "mrp_price",
            "stock",
            "quantity",
            "unit",
            "type",
            "Category",
            "Sub-category",
            "Brand",
            "Status",
        ]
    )
    ws.append(
        [
            "0x4r",
            "Yellow Capsicum - Natural ",
            "ढाई सौ ग्राम ",
            "22014",
            69,
            70,
            0,
            250,
            "gm",
            "child_product",
            "Veggies & Fruits",
            "Salads",
            "Sudh Desi",
            "Enabled",
        ]
    )
    ws.append(
        [
            "22",
            "Rose Apple/Panneer - Natural",
            "आधा किलो",
            "22001",
            145,
            150,
            3,
            500,
            "gm",
            "child_product",
            "Veggies & Fruits",
            "Fruits",
            "Sudh Desi",
            "Enabled",
        ]
    )
    wb.save(path)
    wb.close()


def _sample_match_result() -> MatchResult:
    farmer = FarmerItem(
        row_number=4,
        product_name="Yellow Capsicum",
        product_category="Vegetables",
        delivered_qnty=2.0,
        unit="kg",
        pack_size=0.25,
        count_of_pack=8.0,
        sale_price=55.0,
        mrp=55.0,
    )
    sku = CatalogSKU(
        row_number=2,
        product_id="0x4r",
        parent_product_name="Yellow Capsicum - Natural ",
        child_product_name="ढाई सौ ग्राम ",
        item_code="22014",
        price=69.0,
        mrp_price=70.0,
        stock=0.0,
        quantity=250.0,
        unit="gm",
    )
    return MatchResult(
        farmer_item=farmer,
        decision=MatchDecision.AUTO_MATCH,
        matched_sku=sku,
        score=110.0,
        match_method="deterministic",
        pack_match_source="explicit_unit",
    )


def test_apply_updates_count_of_pack_vs_delivered_qnty(tmp_path: Path) -> None:
    in_catalog = tmp_path / "catalog.xls"
    _create_catalog_workbook(in_catalog)

    out_pack = tmp_path / "updated_pack.xlsx"
    audit_pack = apply_catalog_updates(
        product_file=in_catalog,
        output_file=out_pack,
        sheet_name="Products",
        match_results=[_sample_match_result()],
        stock_mode=StockMode.COUNT_OF_PACK,
    )
    assert audit_pack[0].new_stock == 8.0

    wb_pack = openpyxl.load_workbook(out_pack)
    ws_pack = wb_pack["Products"]
    assert ws_pack.cell(2, 5).value == 55
    assert ws_pack.cell(2, 6).value == 55
    assert ws_pack.cell(2, 7).value == 8
    # Untouched row 3 remains unchanged
    assert ws_pack.cell(3, 5).value == 145
    assert ws_pack.cell(3, 7).value == 3
    wb_pack.close()

    out_deliv = tmp_path / "updated_deliv.xlsx"
    audit_deliv = apply_catalog_updates(
        product_file=in_catalog,
        output_file=out_deliv,
        sheet_name="Products",
        match_results=[_sample_match_result()],
        stock_mode=StockMode.DELIVERED_QNTY,
    )
    assert audit_deliv[0].new_stock == 2.0


def test_verify_cell_diffs_detects_unexpected_edit(tmp_path: Path) -> None:
    orig = tmp_path / "orig.xlsx"
    edited = tmp_path / "edited.xlsx"
    _create_catalog_workbook(orig)
    _create_catalog_workbook(edited)

    wb = openpyxl.load_workbook(edited)
    wb["Products"].cell(3, 2).value = "TAMPERED"
    wb.save(edited)
    wb.close()

    with pytest.raises(AssertionError, match="Unexpected modification"):
        verify_cell_diffs(orig, edited, "Products", expected_changes={})
