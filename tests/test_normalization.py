"""Tests for bilingual cleaning, unit conversion, and pack-size extraction."""

from __future__ import annotations

from catalog_updater.config import load_config
from catalog_updater.normalization import (
    canonicalize_unit,
    clean_product_name,
    parse_child_weight_pack,
)


def test_canonicalize_unit_conversions_and_embedded_unit() -> None:
    kg_pack = canonicalize_unit(0.25, "kg")
    assert kg_pack.amount == 250.0
    assert kg_pack.base_unit == "gm"

    ltr_pack = canonicalize_unit(1.5, "ltr")
    assert ltr_pack.amount == 1500.0
    assert ltr_pack.base_unit == "ml"

    # Real edge case from row 795: quantity=250, unit='250gm'
    embedded = canonicalize_unit(250, "250gm")
    assert embedded.amount == 250.0
    assert embedded.base_unit == "gm"
    assert embedded.source == "embedded_unit"

    bundle = canonicalize_unit(1, "Bundle")
    assert bundle.amount == 1.0
    assert bundle.base_unit == "bundle"


def test_parse_child_weight_range_and_hindi() -> None:
    papaya_range = parse_child_weight_pack("950 - 1050 gm")
    assert papaya_range is not None
    assert papaya_range.base_unit == "gm"
    assert papaya_range.min_amount == 950.0
    assert papaya_range.max_amount == 1050.0
    assert papaya_range.amount == 1000.0
    assert papaya_range.source == "child_weight_range"

    hindi_half = parse_child_weight_pack("आधा किलो")
    assert hindi_half is not None
    assert hindi_half.amount == 500.0
    assert hindi_half.base_unit == "gm"
    assert hindi_half.source == "hindi_child"

    hindi_quarter = parse_child_weight_pack("ढाई सौ ग्राम ")
    assert hindi_quarter is not None
    assert hindi_quarter.amount == 250.0
    assert hindi_quarter.base_unit == "gm"


def test_clean_product_name_removes_noise_and_devanagari() -> None:
    cfg = load_config()
    assert clean_product_name("Cauliflower, 1 pc", cfg.noise_phrases) == "cauliflower"
    assert clean_product_name("Desi Cow Fresh A2 Milk (देसी गाय दूध)", cfg.noise_phrases) == "desi cow a2 milk"
    assert clean_product_name("Snack Cucumber - Natural (From Ooty)", cfg.noise_phrases) == "snack cucumber"
    assert clean_product_name("Palak / Spinach - Natural", cfg.noise_phrases) == "palak spinach"
