"""Four-tab Excel reconciliation and audit report generator."""

from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from catalog_updater.models import (
    AuditUpdateRow,
    CandidateScore,
    DataQualityIssue,
    MatchDecision,
    MatchResult,
    StockMode,
)

_FONT_FAMILY = "Calibri"
_TITLE_FONT = Font(name=_FONT_FAMILY, size=13, bold=True, color="1F3864")
_SECTION_FONT = Font(name=_FONT_FAMILY, size=11, bold=True, color="1F3864")
_HEADER_FONT = Font(name=_FONT_FAMILY, size=10, bold=True, color="FFFFFF")
_BODY_FONT = Font(name=_FONT_FAMILY, size=10, color="1E293B")
_BOLD_BODY_FONT = Font(name=_FONT_FAMILY, size=10, bold=True, color="1E293B")

_HEADER_FILL = PatternFill(fill_type="solid", start_color="1F3864", end_color="1F3864")
_ALT_ROW_FILL = PatternFill(fill_type="solid", start_color="F7F9FC", end_color="F7F9FC")
_LABEL_FILL = PatternFill(fill_type="solid", start_color="EEF2F7", end_color="EEF2F7")

_THIN_SIDE = Side(border_style="thin", color="D9E1F2")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)


def _format_candidate(candidate: CandidateScore | None) -> str:
    if candidate is None:
        return ""
    s = candidate.sku
    child = f" [{s.child_product_name}]" if s.child_product_name else ""
    return (
        f"Row {s.row_number}: {s.parent_product_name}{child} | "
        f"{s.quantity} {s.unit} | Cat={s.category} | "
        f"Score={candidate.total_score:.1f} ({candidate.pack_reason})"
    )


def _style_table_sheet(ws: Worksheet, headers: list[str], rows: list[list[Any]]) -> None:
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, col_idx)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = _CELL_BORDER
    ws.row_dimensions[1].height = 24

    for row_offset, row_values in enumerate(rows, start=2):
        ws.append(row_values)
        use_alt = row_offset % 2 == 1
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row_offset, col_idx)
            cell.font = _BODY_FONT
            cell.border = _CELL_BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if use_alt:
                cell.fill = _ALT_ROW_FILL

    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"

    _autosize_columns(ws)


def _autosize_columns(ws: Worksheet, max_width: int = 48) -> None:
    for col_idx in range(1, ws.max_column + 1):
        max_len = 10
        col_letter = get_column_letter(col_idx)
        for r_idx in range(1, ws.max_row + 1):
            val = ws.cell(r_idx, col_idx).value
            if val is not None:
                longest_line = max((len(line) for line in str(val).splitlines()), default=0)
                max_len = max(max_len, longest_line)
        ws.column_dimensions[col_letter].width = min(max_len + 4, max_width)


def export_reconciliation_report(
    report_path: Path,
    farmer_file: Path,
    product_file: Path,
    output_product_file: Path,
    stock_mode: StockMode,
    use_llm: bool,
    dry_run: bool,
    match_results: list[MatchResult],
    audit_rows: list[AuditUpdateRow],
    issues: list[DataQualityIssue],
) -> None:
    """Create a 4-tab Excel audit workbook summarizing updates, reviews, and unmatched items."""
    wb = openpyxl.Workbook()

    ambiguous = [r for r in match_results if r.decision == MatchDecision.AMBIGUOUS_REVIEW]
    unmatched = [r for r in match_results if r.decision == MatchDecision.UNMATCHED]

    # 1. Summary tab
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum["A1"] = "E-Commerce Catalogue Reconciliation Summary"
    ws_sum["A1"].font = _TITLE_FONT

    run_timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    meta_rows = [
        ("Run Timestamp", run_timestamp),
        ("Farmer Extract Input", str(farmer_file)),
        ("Product Catalogue Input", str(product_file)),
        ("Updated Catalogue Output", str(output_product_file) if not dry_run else "DRY RUN (not written)"),
        ("Stock Increment Mode", stock_mode.value),
        ("LLM Tie-Breaker Enabled", "Yes" if use_llm else "No (deterministic offline)"),
        ("Total Farmer Rows Processed", len(match_results)),
        ("Auto-Updated SKUs", len(audit_rows)),
        ("Flagged for Manual Review", len(ambiguous)),
        ("Unmatched Products", len(unmatched)),
        ("Total Stock Units Added", sum(row.stock_increment_applied for row in audit_rows)),
        ("Total Delivered Qnty (Updated SKUs)", sum(row.delivered_qnty for row in audit_rows)),
        ("Total Count of Pack (Updated SKUs)", sum(row.count_of_pack for row in audit_rows)),
    ]

    ws_sum["A3"] = "Run & Reconciliation Overview"
    ws_sum["A3"].font = _SECTION_FONT
    row_cursor = 4
    for label, value in meta_rows:
        c1 = ws_sum.cell(row_cursor, 1, label)
        c2 = ws_sum.cell(row_cursor, 2, value)
        c1.font = _BOLD_BODY_FONT
        c1.fill = _LABEL_FILL
        c1.border = _CELL_BORDER
        c2.font = _BODY_FONT
        c2.border = _CELL_BORDER
        row_cursor += 1

    row_cursor += 1
    ws_sum.cell(row_cursor, 1, "Ingestion & Data Quality Notes").font = _SECTION_FONT
    row_cursor += 1

    issue_headers = ["Source File", "Row", "Severity", "Code", "Message"]
    for c_idx, h in enumerate(issue_headers, start=1):
        cell = ws_sum.cell(row_cursor, c_idx, h)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.border = _CELL_BORDER
    row_cursor += 1

    if issues:
        for iss in issues:
            vals = [iss.source_file, iss.row_number or "-", iss.severity, iss.code, iss.message]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws_sum.cell(row_cursor, c_idx, v)
                cell.font = _BODY_FONT
                cell.border = _CELL_BORDER
            row_cursor += 1
    else:
        cell = ws_sum.cell(row_cursor, 1, "No ingestion anomalies detected.")
        cell.font = _BODY_FONT

    _autosize_columns(ws_sum, max_width=64)

    # 2. Auto_Updated tab
    ws_auto = wb.create_sheet("Auto_Updated")
    auto_headers = [
        "Farmer Row",
        "Farmer Product",
        "Farmer Category",
        "Catalog Row",
        "Product ID",
        "Item Code",
        "Catalog Parent Name",
        "Catalog Child Name",
        "Old Price",
        "New Price",
        "Old MRP",
        "New MRP",
        "Old Stock",
        "New Stock",
        "Delivered Qnty",
        "Count of Pack",
        "Stock Increment Applied",
        "Stock Mode",
        "Match Score",
        "Match Method",
        "Pack Match Source",
    ]
    auto_data = [
        [
            row.farmer_row,
            row.farmer_product_name,
            row.farmer_category,
            row.catalog_row,
            row.product_id,
            row.item_code,
            row.parent_product_name,
            row.child_product_name,
            row.old_price,
            row.new_price,
            row.old_mrp,
            row.new_mrp,
            row.old_stock,
            row.new_stock,
            row.delivered_qnty,
            row.count_of_pack,
            row.stock_increment_applied,
            row.stock_mode.value,
            row.match_score,
            row.match_method,
            row.pack_match_source,
        ]
        for row in audit_rows
    ]
    _style_table_sheet(ws_auto, auto_headers, auto_data)

    # 3. Ambiguous_Manual_Review tab
    ws_amb = wb.create_sheet("Ambiguous_Manual_Review")
    amb_headers = [
        "Farmer Row",
        "Farmer Product",
        "Farmer Category",
        "Delivered Qnty",
        "Unit",
        "Pack Size",
        "Count of Pack",
        "Sale Price",
        "MRP",
        "Top Score",
        "Flag Reason",
        "Candidate 1",
        "Candidate 2",
        "Candidate 3",
    ]
    amb_data = []
    for res in ambiguous:
        f = res.farmer_item
        cands = res.candidates
        amb_data.append(
            [
                f.row_number,
                f.product_name,
                f.product_category,
                f.delivered_qnty,
                f.unit,
                f.pack_size,
                f.count_of_pack,
                f.sale_price,
                f.mrp,
                res.score,
                res.reason,
                _format_candidate(cands[0] if len(cands) > 0 else None),
                _format_candidate(cands[1] if len(cands) > 1 else None),
                _format_candidate(cands[2] if len(cands) > 2 else None),
            ]
        )
    _style_table_sheet(ws_amb, amb_headers, amb_data)

    # 4. Unmatched_Products tab
    ws_unm = wb.create_sheet("Unmatched_Products")
    unm_headers = [
        "Farmer Row",
        "Farmer Product",
        "Farmer Category",
        "Ordered Quantity",
        "Delivered Qnty",
        "Unit",
        "Cost Price",
        "Pack Size",
        "Count of Pack",
        "Sale Price",
        "MRP",
        "Closest Catalog Candidate",
        "Closest Score",
        "Reason",
    ]
    unm_data = []
    for res in unmatched:
        f = res.farmer_item
        closest = res.candidates[0] if res.candidates else None
        unm_data.append(
            [
                f.row_number,
                f.product_name,
                f.product_category,
                f.ordered_quantity,
                f.delivered_qnty,
                f.unit,
                f.cost_price,
                f.pack_size,
                f.count_of_pack,
                f.sale_price,
                f.mrp,
                _format_candidate(closest),
                res.score,
                res.reason,
            ]
        )
    _style_table_sheet(ws_unm, unm_headers, unm_data)

    report_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(report_path)
    wb.close()
