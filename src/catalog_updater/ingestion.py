"""Magic-byte Excel ingestion and defensive schema validation."""

from __future__ import annotations

import warnings
from collections import Counter
from pathlib import Path
from typing import Any

import openpyxl
import xlrd

from catalog_updater.models import CatalogSKU, DataQualityIssue, FarmerItem

OOXML_MAGIC = b"PK\x03\x04"
BIFF_MAGIC = b"\xD0\xCF\x11\xE0"

FARMER_REQUIRED_COLUMNS = (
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
)

CATALOG_REQUIRED_COLUMNS = (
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
)


def detect_excel_format(file_path: Path) -> str:
    """Detect actual Excel container format using leading magic bytes."""
    if not file_path.exists():
        raise FileNotFoundError(f"Excel file not found: {file_path}")

    header = file_path.read_bytes()[:8]
    if header.startswith(OOXML_MAGIC):
        return "ooxml"
    if header.startswith(BIFF_MAGIC):
        return "biff"
    raise ValueError(
        f"Unsupported file format for '{file_path}': unrecognized magic bytes {header[:4]!r}"
    )


def _read_sheet_rows(file_path: Path, sheet_name: str) -> list[tuple[int, list[Any]]]:
    """Read raw rows (1-based Excel row number, cell values) via magic-byte dispatch."""
    fmt = detect_excel_format(file_path)

    if fmt == "ooxml":
        with warnings.catch_warnings():
            warnings.filterwarnings(
                "ignore",
                message="Unknown extension is not supported and will be removed",
                category=UserWarning,
            )
            with file_path.open("rb") as fh:
                wb = openpyxl.load_workbook(fh, data_only=True, read_only=True)
                try:
                    if sheet_name not in wb.sheetnames:
                        raise ValueError(
                            f"Sheet '{sheet_name}' not found in '{file_path}'. Available: {wb.sheetnames}"
                        )
                    ws = wb[sheet_name]
                    rows: list[tuple[int, list[Any]]] = []
                    for row_idx, row_vals in enumerate(ws.iter_rows(values_only=True), start=1):
                        rows.append((row_idx, list(row_vals)))
                    return rows
                finally:
                    wb.close()

    # Legacy BIFF (.xls)
    wb_xls = xlrd.open_workbook(filename=str(file_path))
    if sheet_name not in wb_xls.sheet_names():
        raise ValueError(
            f"Sheet '{sheet_name}' not found in '{file_path}'. Available: {wb_xls.sheet_names()}"
        )
    ws_xls = wb_xls.sheet_by_name(sheet_name)
    return [
        (r_idx + 1, [ws_xls.cell_value(r_idx, c_idx) for c_idx in range(ws_xls.ncols)])
        for r_idx in range(ws_xls.nrows)
    ]


def _is_blank_row(values: list[Any]) -> bool:
    return all(v is None or (isinstance(v, str) and v.strip() == "") for v in values)


def _to_float(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        cleaned = value.strip().replace(",", "")
        if cleaned == "":
            return None
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def _to_str(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text if text != "" else None


def _build_header_index(header_row: list[Any], required: tuple[str, ...], file_label: str) -> dict[str, int]:
    col_map: dict[str, int] = {}
    for idx, val in enumerate(header_row):
        if val is not None:
            col_map[str(val).strip()] = idx

    missing = [col for col in required if col not in col_map]
    if missing:
        raise ValueError(f"Missing required columns in {file_label}: {missing}")
    return col_map


def load_farmer_extract(
    file_path: Path, sheet_name: str = "Product Orders"
) -> tuple[list[FarmerItem], list[DataQualityIssue]]:
    """Load and validate Farmer Extract rows, handling cached or missing formula values."""
    raw_rows = _read_sheet_rows(file_path, sheet_name)
    if not raw_rows:
        raise ValueError(f"Farmer Extract sheet '{sheet_name}' in '{file_path}' is empty.")

    issues: list[DataQualityIssue] = []
    col_map = _build_header_index(raw_rows[0][1], FARMER_REQUIRED_COLUMNS, file_path.name)

    items: list[FarmerItem] = []
    for row_num, values in raw_rows[1:]:
        if _is_blank_row(values):
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=row_num,
                    severity="INFO",
                    code="EMPTY_ROW_SKIPPED",
                    message="Skipped completely blank row.",
                )
            )
            continue

        def get(col: str) -> Any:
            idx = col_map[col]
            return values[idx] if idx < len(values) else None

        name = _to_str(get("Product name"))
        if not name:
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=row_num,
                    severity="ERROR",
                    code="MISSING_PRODUCT_NAME",
                    message="Row skipped because 'Product name' is blank.",
                )
            )
            continue

        unit = _to_str(get("Unit")) or ""
        delivered_qnty = _to_float(get("Delivered Qnty"))
        pack_size = _to_float(get("Pack Size"))
        sale_price = _to_float(get("Sale Price"))
        mrp = _to_float(get("MRP"))
        count_of_pack = _to_float(get("Count of Pack"))
        ordered_quantity = _to_float(get("Ordered Quantity"))
        cost_price = _to_float(get("Cost Price"))

        if sale_price is None or mrp is None or delivered_qnty is None or pack_size is None:
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=row_num,
                    severity="ERROR",
                    code="INVALID_REQUIRED_NUMERIC",
                    message=(
                        f"Row '{name}' skipped due to missing/non-numeric Sale Price, MRP, "
                        "Delivered Qnty, or Pack Size."
                    ),
                )
            )
            continue

        if any(v < 0 for v in (sale_price, mrp, delivered_qnty, pack_size) if v is not None):
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=row_num,
                    severity="ERROR",
                    code="NEGATIVE_VALUE",
                    message=f"Row '{name}' skipped due to negative price or quantity.",
                )
            )
            continue

        computed_flag = False
        if count_of_pack is None:
            if pack_size == 0:
                issues.append(
                    DataQualityIssue(
                        source_file=file_path.name,
                        row_number=row_num,
                        severity="ERROR",
                        code="ZERO_PACK_SIZE",
                        message=f"Row '{name}' has Pack Size = 0; cannot compute Count of Pack.",
                    )
                )
                continue
            count_of_pack = delivered_qnty / pack_size
            computed_flag = True
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=row_num,
                    severity="INFO",
                    code="COUNT_OF_PACK_COMPUTED",
                    message=(
                        f"Cached formula value missing for '{name}'; computed "
                        f"Count of Pack = {count_of_pack:g}."
                    ),
                )
            )

        items.append(
            FarmerItem(
                row_number=row_num,
                product_name=name,
                product_category=_to_str(get("Product Category")) or "",
                ordered_quantity=ordered_quantity,
                delivered_qnty=delivered_qnty,
                unit=unit,
                cost_price=cost_price,
                pack_size=pack_size,
                count_of_pack=count_of_pack,
                count_of_pack_computed=computed_flag,
                sale_price=sale_price,
                mrp=mrp,
            )
        )

    return items, issues


def load_product_catalog(
    file_path: Path, sheet_name: str = "Products"
) -> tuple[list[CatalogSKU], list[DataQualityIssue]]:
    """Load and validate Product Details rows while preserving exact 1-based row numbers."""
    raw_rows = _read_sheet_rows(file_path, sheet_name)
    if not raw_rows:
        raise ValueError(f"Product catalog sheet '{sheet_name}' in '{file_path}' is empty.")

    issues: list[DataQualityIssue] = []
    col_map = _build_header_index(raw_rows[0][1], CATALOG_REQUIRED_COLUMNS, file_path.name)

    skus: list[CatalogSKU] = []
    pid_counter: Counter[str] = Counter()
    code_counter: Counter[str] = Counter()

    for row_num, values in raw_rows[1:]:
        if _is_blank_row(values):
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=row_num,
                    severity="INFO",
                    code="EMPTY_ROW_SKIPPED",
                    message="Skipped completely blank row.",
                )
            )
            continue

        def get(col: str) -> Any:
            idx = col_map[col]
            return values[idx] if idx < len(values) else None

        product_id = _to_str(get("product_id")) or ""
        parent_name = _to_str(get("parent_product_name"))
        item_code = _to_str(get("item_code")) or ""

        if not parent_name:
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=row_num,
                    severity="WARNING",
                    code="MISSING_PARENT_NAME",
                    message="Catalog row skipped due to missing parent_product_name.",
                )
            )
            continue

        price = _to_float(get("price"))
        mrp_price = _to_float(get("mrp_price"))
        stock = _to_float(get("stock"))
        quantity = _to_float(get("quantity"))

        if price is None or mrp_price is None or stock is None:
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=row_num,
                    severity="WARNING",
                    code="INVALID_NUMERIC_FIELD",
                    message=(
                        f"Catalog row for '{parent_name}' has missing/non-numeric "
                        "price, mrp_price, or stock; defaulting missing values to 0.0."
                    ),
                )
            )
            price = 0.0 if price is None else price
            mrp_price = 0.0 if mrp_price is None else mrp_price
            stock = 0.0 if stock is None else stock

        if product_id:
            pid_counter[product_id] += 1
        if item_code:
            code_counter[item_code] += 1

        raw_child = get("child_product_name")
        child_name = str(raw_child).strip() if raw_child is not None else None
        if child_name == "":
            child_name = None

        skus.append(
            CatalogSKU(
                row_number=row_num,
                product_id=product_id,
                parent_product_name=parent_name,
                child_product_name=child_name,
                item_code=item_code,
                price=price,
                mrp_price=mrp_price,
                stock=stock,
                quantity=quantity,
                unit=_to_str(get("unit")),
                sku_type=_to_str(get("type")),
                category=_to_str(get("Category")),
                sub_category=_to_str(get("Sub-category")),
                brand=_to_str(get("Brand")),
                status=_to_str(get("Status")),
            )
        )

    for pid, count in pid_counter.items():
        if count > 1:
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=None,
                    severity="WARNING",
                    code="DUPLICATE_PRODUCT_ID",
                    message=(
                        f"product_id '{pid}' appears {count} times across catalog rows; "
                        "updates target exact Excel row numbers."
                    ),
                )
            )

    for code, count in code_counter.items():
        if count > 1:
            issues.append(
                DataQualityIssue(
                    source_file=file_path.name,
                    row_number=None,
                    severity="WARNING",
                    code="DUPLICATE_ITEM_CODE",
                    message=f"item_code '{code}' appears {count} times across catalog rows.",
                )
            )

    return skus, issues
