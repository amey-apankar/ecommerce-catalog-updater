"""Typed data models for ingestion, normalization, matching, and audit reporting."""

from __future__ import annotations

from enum import Enum
from pydantic import BaseModel, Field


class StockMode(str, Enum):
    """Controls how delivered quantities increment catalogue stock."""

    COUNT_OF_PACK = "count_of_pack"
    DELIVERED_QNTY = "delivered_qnty"


class MatchDecision(str, Enum):
    """Outcome classification for a single Farmer Extract row."""

    AUTO_MATCH = "AUTO_MATCH"
    AMBIGUOUS_REVIEW = "AMBIGUOUS_REVIEW"
    UNMATCHED = "UNMATCHED"


class PackSpec(BaseModel):
    """Canonicalized pack quantity and unit representation."""

    amount: float | None = None
    base_unit: str | None = None
    raw_unit: str | None = None
    source: str = "unknown"
    min_amount: float | None = None
    max_amount: float | None = None


class DataQualityIssue(BaseModel):
    """Non-fatal validation or data-hygiene finding recorded during ingestion."""

    source_file: str
    row_number: int | None = None
    severity: str = "WARNING"
    code: str
    message: str


class FarmerItem(BaseModel):
    """Validated row from the Farmer Extract workbook."""

    row_number: int
    product_name: str
    product_category: str = ""
    ordered_quantity: float | None = None
    delivered_qnty: float
    unit: str
    cost_price: float | None = None
    pack_size: float
    count_of_pack: float
    count_of_pack_computed: bool = False
    sale_price: float
    mrp: float
    cleaned_name: str = ""
    canonical_pack: PackSpec | None = None


class CatalogSKU(BaseModel):
    """Validated row from the Product Details catalogue workbook."""

    row_number: int
    product_id: str
    parent_product_name: str
    child_product_name: str | None = None
    item_code: str = ""
    price: float
    mrp_price: float
    stock: float
    quantity: float | None = None
    unit: str | None = None
    sku_type: str | None = None
    category: str | None = None
    sub_category: str | None = None
    brand: str | None = None
    status: str | None = None
    cleaned_name: str = ""
    canonical_pack: PackSpec | None = None
    child_weight_pack: PackSpec | None = None


class CandidateScore(BaseModel):
    """Scored catalogue candidate for a Farmer Extract row."""

    sku: CatalogSKU
    total_score: float
    name_score: float
    category_adjustment: float = 0.0
    pack_compatible: bool = False
    pack_match_source: str = "none"
    pack_reason: str = ""


class MatchResult(BaseModel):
    """Final match decision and candidate trace for one Farmer Extract row."""

    farmer_item: FarmerItem
    decision: MatchDecision
    matched_sku: CatalogSKU | None = None
    score: float = 0.0
    match_method: str = "none"
    pack_match_source: str = "none"
    reason: str = ""
    candidates: list[CandidateScore] = Field(default_factory=list)


class AuditUpdateRow(BaseModel):
    """Before/after audit record for an auto-updated catalogue row."""

    farmer_row: int
    farmer_product_name: str
    farmer_category: str
    catalog_row: int
    product_id: str
    item_code: str
    parent_product_name: str
    child_product_name: str
    old_price: float
    new_price: float
    old_mrp: float
    new_mrp: float
    old_stock: float
    new_stock: float
    delivered_qnty: float
    count_of_pack: float
    stock_increment_applied: float
    stock_mode: StockMode
    match_score: float
    match_method: str
    pack_match_source: str
