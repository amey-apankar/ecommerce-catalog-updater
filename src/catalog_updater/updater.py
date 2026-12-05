"""Safe in-place Excel catalogue updater with cell-level diff verification."""

from __future__ import annotations

import warnings
from pathlib import Path
from typing import Any

import openpyxl

from catalog_updater.ingestion import detect_excel_format
from catalog_updater.models import (
    AuditUpdateRow,
    MatchDecision,
    MatchResult,
    StockMode,
)


def _preserve_numeric_type(value: float) -> int | float:
    """Store whole numbers as int to match original Excel cell conventions."""
    rounded = round(value, 6)
    if rounded.is_integer():
        return int(rounded)
    return rounded


def verify_cell_diffs(
    original_path: Path,
    updated_path: Path,
    sheet_name: str,
    expected_changes: dict[tuple[int, int], Any],
) -> None:
    """Assert that only the expected target cells changed and all other cells/sheets remained identical."""
    with warnings.catch_warnings():
        warnings.filterwarnings(
            "ignore",
            message="Unknown extension is not supported and will be removed",
            category=UserWarning,
        )
        with original_path.open("rb") as orig_fh, updated_path.open("rb") as upd_fh:
            wb_orig = openpyxl.load_workbook(orig_fh, data_only=False, read_only=True)
            wb_upd = openpyxl.load_workbook(upd_fh, data_only=False, read_only=True)
            try:
                if wb_orig.sheetnames != wb_upd.sheetnames:
                    raise AssertionError(
                        f"Sheet names mutated: {wb_orig.sheetnames} != {wb_upd.sheetnames}"
                    )

                for sname in wb_orig.sheetnames:
                    ws_o = wb_orig[sname]
                    ws_u = wb_upd[sname]
                    orig_rows = list(ws_o.iter_rows(values_only=True))
                    upd_rows = list(ws_u.iter_rows(values_only=True))
                    if len(orig_rows) != len(upd_rows):
                        raise AssertionError(
                            f"Row count changed in sheet '{sname}': {len(orig_rows)} -> {len(upd_rows)}"
                        )

                    for r_idx, (row_o, row_u) in enumerate(zip(orig_rows, upd_rows), start=1):
                        if len(row_o) != len(row_u):
                            raise AssertionError(
                                f"Column count changed in sheet '{sname}' row {r_idx}"
                            )
                        for c_idx, (val_o, val_u) in enumerate(zip(row_o, row_u), start=1):
                            if sname == sheet_name and (r_idx, c_idx) in expected_changes:
                                exp = expected_changes[(r_idx, c_idx)]
                                if val_u != exp:
                                    raise AssertionError(
                                        f"Updated cell ({r_idx}, {c_idx}) mismatch: got {val_u!r}, expected {exp!r}"
                                    )
                            elif val_o != val_u:
                                raise AssertionError(
                                    f"Unexpected modification in sheet '{sname}' cell ({r_idx}, {c_idx}): "
                                    f"{val_o!r} -> {val_u!r}"
                                )
            finally:
                wb_orig.close()
                wb_upd.close()


def apply_catalog_updates(
    product_file: Path,
    output_file: Path,
    sheet_name: str,
    match_results: list[MatchResult],
    stock_mode: StockMode,
    dry_run: bool = False,
) -> list[AuditUpdateRow]:
    """Update price, mrp_price, and stock in-place for AUTO_MATCH rows without altering other cells."""
    fmt = detect_excel_format(product_file)
    if fmt != "ooxml":
        raise ValueError(
            f"In-place style-preserving write requires an OOXML workbook; '{product_file}' is {fmt}."
        )

    auto_matches = [
        res
        for res in match_results
        if res.decision == MatchDecision.AUTO_MATCH and res.matched_sku is not None
    ]

    with warnings.catch_warnings():
        warnings.filterwarnings(
            "ignore",
            message="Unknown extension is not supported and will be removed",
            category=UserWarning,
        )
        with product_file.open("rb") as fh:
            wb = openpyxl.load_workbook(fh, data_only=False)

    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet '{sheet_name}' not found in '{product_file}'.")

        ws = wb[sheet_name]
        header_map: dict[str, int] = {}
        for c_idx in range(1, ws.max_column + 1):
            val = ws.cell(1, c_idx).value
            if val is not None:
                header_map[str(val).strip()] = c_idx

        for required_col in ("price", "mrp_price", "stock"):
            if required_col not in header_map:
                raise ValueError(f"Required column '{required_col}' missing from '{sheet_name}'.")

        price_col = header_map["price"]
        mrp_col = header_map["mrp_price"]
        stock_col = header_map["stock"]

        audit_rows: list[AuditUpdateRow] = []
        expected_changes: dict[tuple[int, int], Any] = {}
        updated_catalog_rows: set[int] = set()

        for res in auto_matches:
            farmer = res.farmer_item
            sku = res.matched_sku
            assert sku is not None

            if sku.row_number in updated_catalog_rows:
                raise ValueError(
                    f"Duplicate update target detected for catalog row {sku.row_number} "
                    f"('{sku.parent_product_name}')."
                )
            updated_catalog_rows.add(sku.row_number)

            increment = (
                farmer.count_of_pack
                if stock_mode == StockMode.COUNT_OF_PACK
                else farmer.delivered_qnty
            )

            old_price_raw = ws.cell(sku.row_number, price_col).value
            old_mrp_raw = ws.cell(sku.row_number, mrp_col).value
            old_stock_raw = ws.cell(sku.row_number, stock_col).value

            old_price = float(old_price_raw) if old_price_raw is not None else sku.price
            old_mrp = float(old_mrp_raw) if old_mrp_raw is not None else sku.mrp_price
            old_stock = float(old_stock_raw) if old_stock_raw is not None else sku.stock

            new_price_val = _preserve_numeric_type(farmer.sale_price)
            new_mrp_val = _preserve_numeric_type(farmer.mrp)
            new_stock_val = _preserve_numeric_type(old_stock + increment)

            ws.cell(sku.row_number, price_col).value = new_price_val
            ws.cell(sku.row_number, mrp_col).value = new_mrp_val
            ws.cell(sku.row_number, stock_col).value = new_stock_val

            expected_changes[(sku.row_number, price_col)] = new_price_val
            expected_changes[(sku.row_number, mrp_col)] = new_mrp_val
            expected_changes[(sku.row_number, stock_col)] = new_stock_val

            audit_rows.append(
                AuditUpdateRow(
                    farmer_row=farmer.row_number,
                    farmer_product_name=farmer.product_name,
                    farmer_category=farmer.product_category,
                    catalog_row=sku.row_number,
                    product_id=sku.product_id,
                    item_code=sku.item_code,
                    parent_product_name=sku.parent_product_name,
                    child_product_name=sku.child_product_name or "",
                    old_price=old_price,
                    new_price=float(new_price_val),
                    old_mrp=old_mrp,
                    new_mrp=float(new_mrp_val),
                    old_stock=old_stock,
                    new_stock=float(new_stock_val),
                    delivered_qnty=farmer.delivered_qnty,
                    count_of_pack=farmer.count_of_pack,
                    stock_increment_applied=increment,
                    stock_mode=stock_mode,
                    match_score=res.score,
                    match_method=res.match_method,
                    pack_match_source=res.pack_match_source,
                )
            )

        if not dry_run:
            output_file.parent.mkdir(parents=True, exist_ok=True)
            wb.save(output_file)
            verify_cell_diffs(product_file, output_file, sheet_name, expected_changes)

        return audit_rows
    finally:
        wb.close()
