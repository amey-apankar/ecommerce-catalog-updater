"""End-to-end integration test against the actual input Excel files."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from catalog_updater.cli import main


def test_end_to_end_pipeline_on_real_workbooks(tmp_path: Path) -> None:
    out_product = tmp_path / "Updated_Product_Details.xlsx"
    out_report = tmp_path / "Reconciliation_Report.xlsx"

    exit_code = main(
        [
            "--config",
            "config.yaml",
            "--output-product",
            str(out_product),
            "--report",
            str(out_report),
        ]
    )
    assert exit_code == 0
    assert out_product.exists()
    assert out_report.exists()

    # Check Updated_Product_Details.xlsx exact modified cells & preserved untouched rows
    wb_out = openpyxl.load_workbook(out_product, data_only=False)
    ws_out = wb_out["Products"]
    assert ws_out.auto_filter.ref == "K1:K818"
    assert ws_out.max_row == 818

    # Row 89: Palak / Spinach - Natural (stock 990 + 45 = 1035, price 29, mrp 30)
    assert ws_out.cell(89, 5).value == 29
    assert ws_out.cell(89, 6).value == 30
    assert ws_out.cell(89, 7).value == 1035

    # Row 517: Yellow Capsicum - Natural 250gm (stock 0 + 8 = 8, price 55, mrp 55)
    assert ws_out.cell(517, 5).value == 55
    assert ws_out.cell(517, 6).value == 55
    assert ws_out.cell(517, 7).value == 8

    # Row 527: Raw Banana (stock 1 + 4 = 5, price 21, mrp 25)
    assert ws_out.cell(527, 5).value == 21
    assert ws_out.cell(527, 6).value == 25
    assert ws_out.cell(527, 7).value == 5

    # Row 522: Papaya (stock 3 + 5 = 8, price 55, mrp 55)
    assert ws_out.cell(522, 5).value == 55
    assert ws_out.cell(522, 6).value == 55
    assert ws_out.cell(522, 7).value == 8

    # Row 68 & 69: Rose Apple must remain untouched
    assert ws_out.cell(68, 5).value == 145
    assert ws_out.cell(68, 7).value == 0
    assert ws_out.cell(69, 5).value == 279
    assert ws_out.cell(69, 7).value == 10
    wb_out.close()

    # Check Reconciliation_Report.xlsx tabs & row counts
    wb_rep = openpyxl.load_workbook(out_report, data_only=True)
    assert wb_rep.sheetnames == [
        "Summary",
        "Auto_Updated",
        "Ambiguous_Manual_Review",
        "Unmatched_Products",
    ]
    assert wb_rep["Auto_Updated"].max_row == 5  # 1 header + 4 rows
    assert wb_rep["Ambiguous_Manual_Review"].max_row == 2  # 1 header + 1 row (Rose Apple)
    assert wb_rep["Unmatched_Products"].max_row == 5  # 1 header + 4 rows
    wb_rep.close()
