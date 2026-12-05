"""YAML configuration loader and Pydantic schema validation."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import yaml
from pydantic import BaseModel, Field

from catalog_updater.models import StockMode


class PathsConfig(BaseModel):
    farmer_file: Path = Path("data/input/Farmer Extract XL.xls")
    product_file: Path = Path("data/input/Product Details XL.xls")
    output_product_file: Path = Path("output/Updated_Product_Details.xlsx")
    reconciliation_report: Path = Path("output/Reconciliation_Report.xlsx")


class SheetsConfig(BaseModel):
    farmer_sheet: str = "Product Orders"
    product_sheet: str = "Products"


class StockConfig(BaseModel):
    mode: StockMode = StockMode.COUNT_OF_PACK


class MatchingConfig(BaseModel):
    min_name_score: float = 65.0
    auto_match_threshold: float = 82.0
    ambiguous_threshold: float = 65.0
    tie_margin: float = 8.0
    top_k: int = 5
    pack_tolerance_ratio: float = 0.06
    allow_child_weight_range_fallback: bool = True
    use_llm: bool = False
    llm_model: str = "gpt-4o-mini"


class CategoriesConfig(BaseModel):
    inactive_name: str = "Not Used"
    active_priority_boost: float = 10.0
    subcategory_match_boost: float = 6.0
    not_used_penalty: float = -12.0
    incompatible_category_penalty: float = -30.0
    farmer_to_catalog_categories: dict[str, list[str]] = Field(default_factory=dict)
    farmer_to_catalog_subcategories: dict[str, list[str]] = Field(default_factory=dict)
    incompatible_categories: list[str] = Field(default_factory=list)


class AppConfig(BaseModel):
    paths: PathsConfig = Field(default_factory=PathsConfig)
    sheets: SheetsConfig = Field(default_factory=SheetsConfig)
    stock: StockConfig = Field(default_factory=StockConfig)
    matching: MatchingConfig = Field(default_factory=MatchingConfig)
    categories: CategoriesConfig = Field(default_factory=CategoriesConfig)
    synonyms: list[list[str]] = Field(default_factory=list)
    noise_phrases: list[str] = Field(default_factory=list)


def load_config(config_path: Path | str | None = None) -> AppConfig:
    """Load and validate configuration from YAML, falling back to defaults if omitted."""
    if config_path is None:
        default_path = Path("config.yaml")
        if not default_path.exists():
            return AppConfig()
        config_path = default_path

    path = Path(config_path)
    if not path.exists():
        raise FileNotFoundError(f"Configuration file not found: {path}")

    raw: dict[str, Any] = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    return AppConfig.model_validate(raw)
