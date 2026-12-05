"""Text cleaning, Hindi/English synonym normalization, and pack-size canonicalization."""

from __future__ import annotations

import re
import unicodedata

from catalog_updater.config import AppConfig
from catalog_updater.models import CatalogSKU, FarmerItem, PackSpec

_UNIT_ALIASES: dict[str, tuple[str, float]] = {
    "g": ("gm", 1.0),
    "gm": ("gm", 1.0),
    "gms": ("gm", 1.0),
    "gram": ("gm", 1.0),
    "grams": ("gm", 1.0),
    "kg": ("gm", 1000.0),
    "kgs": ("gm", 1000.0),
    "kilogram": ("gm", 1000.0),
    "kilograms": ("gm", 1000.0),
    "ml": ("ml", 1.0),
    "milliliter": ("ml", 1.0),
    "milliliters": ("ml", 1.0),
    "l": ("ml", 1000.0),
    "lt": ("ml", 1000.0),
    "ltr": ("ml", 1000.0),
    "ltrs": ("ml", 1000.0),
    "liter": ("ml", 1000.0),
    "litre": ("ml", 1000.0),
    "liters": ("ml", 1000.0),
    "litres": ("ml", 1000.0),
    "pc": ("piece", 1.0),
    "pcs": ("piece", 1.0),
    "piece": ("piece", 1.0),
    "pieces": ("piece", 1.0),
    "bundle": ("bundle", 1.0),
    "bundles": ("bundle", 1.0),
    "bunch": ("bundle", 1.0),
    "punnet": ("punnet", 1.0),
    "punnets": ("punnet", 1.0),
}

_HINDI_PACK_PATTERNS: list[tuple[str, float, str]] = [
    (r"ढाई\s*सौ\s*(?:ग्राम)?", 250.0, "gm"),
    (r"आधा\s*किलो", 500.0, "gm"),
    (r"एक\s*किलो", 1000.0, "gm"),
    (r"दो\s*किलो", 2000.0, "gm"),
    (r"सौ\s*ग्राम", 100.0, "gm"),
    (r"आधा\s*लीटर", 500.0, "ml"),
    (r"एक\s*लीटर", 1000.0, "ml"),
    (r"ढाई\s*लीटर", 2500.0, "ml"),
    (r"^\s*एक\s*$", 1.0, "piece"),
]

_EMBEDDED_UNIT_RE = re.compile(r"^\s*(\d+(?:\.\d+)?)\s*([a-zA-Z]+)\s*$")
_WEIGHT_RANGE_RE = re.compile(
    r"(\d+(?:\.\d+)?)\s*[-–to]+\s*(\d+(?:\.\d+)?)\s*(gm|gms|g|kg|kgs|ml|ltr|l)\b",
    re.IGNORECASE,
)
_SINGLE_WEIGHT_RE = re.compile(
    r"\b(\d+(?:\.\d+)?)\s*(gm|gms|g|kg|kgs|ml|ltr|l)\b",
    re.IGNORECASE,
)
_TRAILING_PACK_HINT_RE = re.compile(
    r",?\s*\b\d+(?:\.\d+)?\s*(?:pc|pcs|piece|gm|gms|g|kg|ml|ltr|bundle)\b",
    re.IGNORECASE,
)
_PAREN_NOISE_RE = re.compile(r"\([^)]*?(?:refund|rs\s*\d+|pre-order|discounted)[^)]*\)", re.IGNORECASE)
_DEVANAGARI_RE = re.compile(r"[\u0900-\u097F]+")


def canonicalize_unit(amount: float | None, unit: str | None, source: str = "explicit_unit") -> PackSpec:
    """Convert raw quantity + unit (including embedded values like '250gm') to canonical PackSpec."""
    if not unit:
        return PackSpec(amount=amount, base_unit=None, raw_unit=unit, source="unknown")

    raw_unit = unit.strip()
    embedded = _EMBEDDED_UNIT_RE.match(raw_unit)
    if embedded:
        emb_amount = float(embedded.group(1))
        emb_unit = embedded.group(2).lower()
        if emb_unit in _UNIT_ALIASES:
            base_unit, mult = _UNIT_ALIASES[emb_unit]
            return PackSpec(
                amount=emb_amount * mult,
                base_unit=base_unit,
                raw_unit=raw_unit,
                source="embedded_unit",
            )

    unit_key = raw_unit.lower()
    if unit_key in _UNIT_ALIASES and amount is not None:
        base_unit, mult = _UNIT_ALIASES[unit_key]
        return PackSpec(
            amount=float(amount) * mult,
            base_unit=base_unit,
            raw_unit=raw_unit,
            source=source,
        )

    return PackSpec(amount=amount, base_unit=unit_key, raw_unit=raw_unit, source=source)


def parse_child_weight_pack(child_name: str | None) -> PackSpec | None:
    """Extract secondary pack weight/volume from child_product_name ranges or Hindi phrases."""
    if not child_name:
        return None

    text = unicodedata.normalize("NFKC", child_name).strip()
    if not text or text == "-":
        return None

    range_match = _WEIGHT_RANGE_RE.search(text)
    if range_match:
        low = float(range_match.group(1))
        high = float(range_match.group(2))
        unit_key = range_match.group(3).lower()
        if unit_key in _UNIT_ALIASES:
            base_unit, mult = _UNIT_ALIASES[unit_key]
            low_c = low * mult
            high_c = high * mult
            return PackSpec(
                amount=(low_c + high_c) / 2.0,
                min_amount=low_c,
                max_amount=high_c,
                base_unit=base_unit,
                raw_unit=range_match.group(3),
                source="child_weight_range",
            )

    single_match = _SINGLE_WEIGHT_RE.search(text)
    if single_match:
        val = float(single_match.group(1))
        unit_key = single_match.group(2).lower()
        if unit_key in _UNIT_ALIASES:
            base_unit, mult = _UNIT_ALIASES[unit_key]
            return PackSpec(
                amount=val * mult,
                base_unit=base_unit,
                raw_unit=single_match.group(2),
                source="child_single_weight",
            )

    for pattern, amt, base_unit in _HINDI_PACK_PATTERNS:
        if re.search(pattern, text):
            return PackSpec(
                amount=amt,
                base_unit=base_unit,
                raw_unit=text,
                source="hindi_child",
            )

    return None


def clean_product_name(name: str, noise_phrases: list[str] | None = None) -> str:
    """Normalize bilingual product names by removing noise descriptors, Devanagari, and punctuation."""
    text = unicodedata.normalize("NFKC", name).lower()
    text = _PAREN_NOISE_RE.sub(" ", text)
    text = _DEVANAGARI_RE.sub(" ", text)
    text = _TRAILING_PACK_HINT_RE.sub(" ", text)

    # Remove common noise phrases longest-first to avoid partial fragments
    if noise_phrases:
        for phrase in sorted(noise_phrases, key=len, reverse=True):
            escaped = re.escape(phrase.lower().strip())
            text = re.sub(rf"\b{escaped}\b", " ", text)

    text = re.sub(r"[/\\|()\[\],.;:–—-]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def build_synonym_replacements(synonym_groups: list[list[str]]) -> list[tuple[str, str]]:
    """Build longest-first (term -> canonical_tag) pairs for bilingual synonym expansion."""
    pairs: list[tuple[str, str]] = []
    for idx, group in enumerate(synonym_groups):
        if not group:
            continue
        canonical = group[0].strip().lower()
        for term in group:
            cleaned_term = term.strip().lower()
            if cleaned_term and cleaned_term != canonical:
                pairs.append((cleaned_term, canonical))
    pairs.sort(key=lambda item: len(item[0]), reverse=True)
    return pairs


def apply_synonyms(cleaned_name: str, replacements: list[tuple[str, str]]) -> str:
    """Map synonym tokens/phrases to their shared canonical English term."""
    text = cleaned_name
    for term, canonical in replacements:
        text = re.sub(rf"\b{re.escape(term)}\b", canonical, text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_farmer_item(item: FarmerItem, config: AppConfig) -> FarmerItem:
    """Return a copy of FarmerItem populated with cleaned_name and canonical_pack."""
    cleaned = clean_product_name(item.product_name, config.noise_phrases)
    pack = canonicalize_unit(item.pack_size, item.unit, source="explicit_unit")
    return item.model_copy(update={"cleaned_name": cleaned, "canonical_pack": pack})


def normalize_catalog_sku(sku: CatalogSKU, config: AppConfig) -> CatalogSKU:
    """Return a copy of CatalogSKU populated with cleaned_name and pack representations."""
    cleaned = clean_product_name(sku.parent_product_name, config.noise_phrases)
    primary_pack = canonicalize_unit(sku.quantity, sku.unit, source="explicit_unit")
    child_pack = parse_child_weight_pack(sku.child_product_name)
    return sku.model_copy(
        update={
            "cleaned_name": cleaned,
            "canonical_pack": primary_pack,
            "child_weight_pack": child_pack,
        }
    )
