"""Tests for product matching, pack-mismatch safety, category priority, and LLM fallback."""

from __future__ import annotations

from types import SimpleNamespace

from catalog_updater.config import AppConfig, load_config
from catalog_updater.matcher import match_farmer_items
from catalog_updater.models import CatalogSKU, FarmerItem, MatchDecision
from catalog_updater.normalization import normalize_catalog_sku, normalize_farmer_item


def _make_farmer(name: str, cat: str, qty: float, unit: str, pack: float) -> FarmerItem:
    return FarmerItem(
        row_number=2,
        product_name=name,
        product_category=cat,
        delivered_qnty=qty,
        unit=unit,
        pack_size=pack,
        count_of_pack=qty / pack,
        sale_price=50,
        mrp=55,
    )


def _make_sku(
    row: int,
    parent: str,
    child: str | None,
    qty: float,
    unit: str,
    cat: str,
    sub: str,
) -> CatalogSKU:
    return CatalogSKU(
        row_number=row,
        product_id=f"id-{row}",
        parent_product_name=parent,
        child_product_name=child,
        item_code=f"CODE-{row}",
        price=40,
        mrp_price=45,
        stock=10,
        quantity=qty,
        unit=unit,
        sku_type="child_product",
        category=cat,
        sub_category=sub,
        status="Enabled",
    )


def test_active_category_beats_not_used() -> None:
    cfg = load_config()
    farmer = normalize_farmer_item(_make_farmer("Palak", "Leafy Vegetables", 5, "Bundle", 1), cfg)
    skus = [
        normalize_catalog_sku(_make_sku(10, "Palak - Natural", "-", 1, "Bundle", "Not Used", "Not Used"), cfg),
        normalize_catalog_sku(
            _make_sku(20, "Palak / Spinach - Natural", "-", 1, "Bundle", "Veggies & Fruits", "Leafy Vegetables"),
            cfg,
        ),
    ]
    res = match_farmer_items([farmer], skus, cfg)[0]
    assert res.decision == MatchDecision.AUTO_MATCH
    assert res.matched_sku is not None
    assert res.matched_sku.row_number == 20


def test_rose_apple_pack_mismatch_flagged_ambiguous() -> None:
    cfg = load_config()
    farmer = normalize_farmer_item(_make_farmer("Rose Apple", "Fruits", 2, "kg", 0.25), cfg)
    skus = [
        normalize_catalog_sku(
            _make_sku(68, "Rose Apple/Panneer - Natural", "आधा किलो", 500, "gm", "Veggies & Fruits", "Fruits"),
            cfg,
        ),
        normalize_catalog_sku(
            _make_sku(69, "Rose Apple/Panneer - Natural", "एक किलो", 1, "kg", "Veggies & Fruits", "Fruits"),
            cfg,
        ),
    ]
    res = match_farmer_items([farmer], skus, cfg)[0]
    assert res.decision == MatchDecision.AMBIGUOUS_REVIEW
    assert res.matched_sku is None
    assert "VARIANT_PACK_MISMATCH" in res.reason


def test_beetroot_ooty_does_not_match_beetroot_kanji_or_ooty_cucumber() -> None:
    cfg = load_config()
    farmer = normalize_farmer_item(_make_farmer("Beetroot Ooty", "Vegetables", 1.5, "kg", 0.5), cfg)
    skus = [
        normalize_catalog_sku(
            _make_sku(282, "Snack Cucumber - Natural (From Ooty)", "आधा किलो", 500, "gm", "Not Used", "Not Used"),
            cfg,
        ),
        normalize_catalog_sku(
            _make_sku(673, "Kanji Traditional Drink (Beetroot) - Natural", "ढाई सौ", 250, "ml", "Ready to Eat", "Drinks"),
            cfg,
        ),
    ]
    res = match_farmer_items([farmer], skus, cfg)[0]
    assert res.decision == MatchDecision.UNMATCHED


def test_papaya_weight_range_toggle() -> None:
    cfg = load_config()
    farmer = normalize_farmer_item(_make_farmer("Papaya", "Fruits", 5, "kg", 1), cfg)
    sku = normalize_catalog_sku(
        _make_sku(522, "Papaya", "950 - 1050 gm", 1, "Piece", "Veggies & Fruits", "Fruits"),
        cfg,
    )

    res_auto = match_farmer_items([farmer], [sku], cfg)[0]
    assert res_auto.decision == MatchDecision.AUTO_MATCH
    assert res_auto.pack_match_source == "child_weight_range"

    strict_cfg: AppConfig = cfg.model_copy(
        update={"matching": cfg.matching.model_copy(update={"allow_child_weight_range_fallback": False})}
    )
    res_strict = match_farmer_items([farmer], [sku], strict_cfg)[0]
    assert res_strict.decision == MatchDecision.AMBIGUOUS_REVIEW
    assert "VARIANT_PACK_MISMATCH" in res_strict.reason


def test_llm_tie_breaker_offline_fallback(monkeypatch) -> None:
    cfg = load_config()
    llm_cfg = cfg.model_copy(update={"matching": cfg.matching.model_copy(update={"use_llm": True})})
    monkeypatch.delenv("OPENAI_API_KEY", raising=False)

    farmer = normalize_farmer_item(_make_farmer("Yellow Capsicum", "Vegetables", 2, "kg", 0.25), llm_cfg)
    skus = [
        normalize_catalog_sku(
            _make_sku(517, "Yellow Capsicum - Natural", "250 gm", 250, "gm", "Veggies & Fruits", "Salads"),
            llm_cfg,
        ),
        normalize_catalog_sku(
            _make_sku(999, "Yellow Capsicum - Natural", "250 gm", 250, "gm", "Veggies & Fruits", "Salads"),
            llm_cfg,
        ),
    ]
    res = match_farmer_items([farmer], skus, llm_cfg)[0]
    assert res.decision == MatchDecision.AMBIGUOUS_REVIEW
    assert "MULTIPLE_CLOSE_CANDIDATES" in res.reason
