"""Two-stage product matcher: deterministic/fuzzy scoring with optional LLM tie-breaker."""

from __future__ import annotations

import logging
import os
from typing import Iterable

from pydantic import BaseModel
from rapidfuzz import fuzz

from catalog_updater.config import AppConfig
from catalog_updater.models import (
    CandidateScore,
    CatalogSKU,
    FarmerItem,
    MatchDecision,
    MatchResult,
    PackSpec,
)
from catalog_updater.normalization import apply_synonyms, build_synonym_replacements

logger = logging.getLogger(__name__)


class _LLMMatchDecision(BaseModel):
    selected_row_number: int | None
    confidence: float
    reasoning: str


def _packs_compatible(
    farmer_pack: PackSpec | None,
    catalog_pack: PackSpec | None,
    tolerance_ratio: float,
) -> tuple[bool, str]:
    if not farmer_pack or not catalog_pack:
        return False, "missing pack metadata"
    if not farmer_pack.base_unit or not catalog_pack.base_unit:
        return False, "missing base unit"
    if farmer_pack.base_unit != catalog_pack.base_unit:
        return False, f"unit mismatch ({farmer_pack.base_unit} vs {catalog_pack.base_unit})"
    if farmer_pack.amount is None or catalog_pack.amount is None:
        return False, "missing pack quantity"

    f_amt = farmer_pack.amount
    if catalog_pack.min_amount is not None and catalog_pack.max_amount is not None:
        low = catalog_pack.min_amount * (1.0 - tolerance_ratio)
        high = catalog_pack.max_amount * (1.0 + tolerance_ratio)
        if low <= f_amt <= high:
            return True, (
                f"matched range {catalog_pack.min_amount:g}-{catalog_pack.max_amount:g} "
                f"{catalog_pack.base_unit}"
            )
        return False, (
            f"amount {f_amt:g} {farmer_pack.base_unit} outside "
            f"{catalog_pack.min_amount:g}-{catalog_pack.max_amount:g} {catalog_pack.base_unit}"
        )

    c_amt = catalog_pack.amount
    if c_amt == 0:
        return False, "catalog pack quantity is 0"
    diff_ratio = abs(f_amt - c_amt) / max(f_amt, c_amt)
    if diff_ratio <= tolerance_ratio:
        return True, f"exact/within tolerance ({f_amt:g} {farmer_pack.base_unit})"
    return False, f"pack size mismatch ({f_amt:g} vs {c_amt:g} {farmer_pack.base_unit})"


def _evaluate_sku_pack(
    farmer: FarmerItem, sku: CatalogSKU, config: AppConfig
) -> tuple[bool, str, str]:
    ok, reason = _packs_compatible(
        farmer.canonical_pack,
        sku.canonical_pack,
        config.matching.pack_tolerance_ratio,
    )
    if ok:
        return True, sku.canonical_pack.source if sku.canonical_pack else "primary_pack", reason

    if config.matching.allow_child_weight_range_fallback and sku.child_weight_pack is not None:
        child_ok, child_reason = _packs_compatible(
            farmer.canonical_pack,
            sku.child_weight_pack,
            config.matching.pack_tolerance_ratio,
        )
        if child_ok:
            return True, sku.child_weight_pack.source, child_reason

    return False, "none", reason


def _compute_name_score(
    farmer_clean: str,
    farmer_syn: str,
    catalog_clean: str,
    catalog_syn: str,
) -> float:
    """Blend token_sort, token_set, and WRatio to reward full matches and penalize stray single-token hits."""
    if not farmer_clean or not catalog_clean:
        return 0.0

    def pair_score(a: str, b: str, subset_floor_single: float) -> float:
        a_tokens = set(a.split())
        b_tokens = set(b.split())
        if not a_tokens or not b_tokens:
            return 0.0

        token_sort = fuzz.token_sort_ratio(a, b)
        token_set = fuzz.token_set_ratio(a, b)
        wratio = fuzz.WRatio(a, b)
        blended = 0.45 * token_sort + 0.35 * token_set + 0.20 * wratio

        if a_tokens.issubset(b_tokens):
            overlap_floor = subset_floor_single if len(a_tokens) == 1 else 94.0
            blended = max(blended, overlap_floor)
        return min(100.0, blended)

    raw_score = pair_score(farmer_clean, catalog_clean, subset_floor_single=94.0)
    syn_score = pair_score(farmer_syn, catalog_syn, subset_floor_single=86.0) * 0.85
    return max(raw_score, syn_score)


def _compute_category_adjustment(farmer: FarmerItem, sku: CatalogSKU, config: AppConfig) -> float:
    cats = config.categories
    f_cat = farmer.product_category.strip().lower()
    sku_cat = (sku.category or "").strip()
    sku_sub = (sku.sub_category or "").strip()

    if sku_cat == cats.inactive_name:
        return cats.not_used_penalty

    if sku_cat in cats.incompatible_categories:
        return cats.incompatible_category_penalty

    adj = 0.0
    expected_cats = cats.farmer_to_catalog_categories.get(f_cat, [])
    if sku_cat in expected_cats:
        adj += cats.active_priority_boost

    expected_subs = cats.farmer_to_catalog_subcategories.get(f_cat, [])
    if sku_sub in expected_subs:
        adj += cats.subcategory_match_boost

    return adj


def _llm_tie_breaker(
    farmer: FarmerItem,
    candidates: list[CandidateScore],
    config: AppConfig,
) -> CandidateScore | None:
    """Invoke OpenAI structured output to disambiguate medium-confidence candidates when enabled."""
    if not config.matching.use_llm:
        return None

    api_key = os.getenv("OPENAI_API_KEY", "").strip()
    if not api_key:
        logger.info("OPENAI_API_KEY not set; skipping LLM tie-breaker for '%s'.", farmer.product_name)
        return None

    try:
        from openai import OpenAI
    except ImportError:
        logger.warning("openai package unavailable; falling back to deterministic match.")
        return None

    candidate_lines = []
    by_row: dict[int, CandidateScore] = {}
    for c in candidates:
        s = c.sku
        by_row[s.row_number] = c
        candidate_lines.append(
            f"- row={s.row_number} | parent={s.parent_product_name!r} | child={s.child_product_name!r} "
            f"| qty={s.quantity} {s.unit} | category={s.category!r} | sub={s.sub_category!r} "
            f"| pack_compatible={c.pack_compatible} ({c.pack_reason})"
        )

    prompt = (
        "You are matching a farmer delivery line item to an e-commerce product catalogue SKU.\n"
        "Only select a row_number if it represents the exact same product AND compatible pack size/unit.\n"
        "If none match or the pack size conflicts, return selected_row_number = null.\n\n"
        f"Farmer item: name={farmer.product_name!r}, category={farmer.product_category!r}, "
        f"pack={farmer.pack_size} {farmer.unit}\n\n"
        "Candidates:\n" + "\n".join(candidate_lines)
    )

    try:
        client = OpenAI(api_key=api_key)
        model_name = os.getenv("OPENAI_MODEL", config.matching.llm_model)
        response = client.beta.chat.completions.parse(
            model=model_name,
            temperature=0.0,
            messages=[
                {"role": "system", "content": "Return strict JSON matching the schema."},
                {"role": "user", "content": prompt},
            ],
            response_format=_LLMMatchDecision,
        )
        parsed = response.choices[0].message.parsed
        if parsed and parsed.selected_row_number in by_row and parsed.confidence >= 0.85:
            chosen = by_row[parsed.selected_row_number]
            if chosen.pack_compatible:
                return chosen
    except Exception as exc:  # pragma: no cover - network/SDK failure fallback
        logger.warning("LLM tie-breaker failed for '%s': %s", farmer.product_name, exc)

    return None


def match_farmer_items(
    farmer_items: Iterable[FarmerItem],
    catalog_skus: list[CatalogSKU],
    config: AppConfig,
) -> list[MatchResult]:
    """Match normalized FarmerItem records against normalized CatalogSKU records."""
    syn_replacements = build_synonym_replacements(config.synonyms)
    catalog_syn_map = {
        sku.row_number: apply_synonyms(sku.cleaned_name, syn_replacements)
        for sku in catalog_skus
    }

    results: list[MatchResult] = []
    mcfg = config.matching

    for farmer in farmer_items:
        farmer_syn = apply_synonyms(farmer.cleaned_name, syn_replacements)
        scored: list[CandidateScore] = []

        for sku in catalog_skus:
            name_score = _compute_name_score(
                farmer.cleaned_name,
                farmer_syn,
                sku.cleaned_name,
                catalog_syn_map[sku.row_number],
            )
            if name_score < 40.0:
                continue

            cat_adj = _compute_category_adjustment(farmer, sku, config)
            pack_ok, pack_source, pack_reason = _evaluate_sku_pack(farmer, sku, config)
            total_score = max(0.0, min(115.0, name_score + cat_adj))

            scored.append(
                CandidateScore(
                    sku=sku,
                    total_score=round(total_score, 2),
                    name_score=round(name_score, 2),
                    category_adjustment=round(cat_adj, 2),
                    pack_compatible=pack_ok,
                    pack_match_source=pack_source,
                    pack_reason=pack_reason,
                )
            )

        # Rank pack-compatible candidates ahead when total scores are similar
        scored.sort(key=lambda c: (c.pack_compatible, c.total_score, c.name_score), reverse=True)
        top_candidates = scored[: mcfg.top_k]

        # Enforce minimum lexical/synonym name score before category boosts can qualify a match
        qualified = [c for c in scored if c.name_score >= mcfg.min_name_score]
        by_score = sorted(qualified, key=lambda c: (c.total_score, c.name_score), reverse=True)
        best_overall = by_score[0] if by_score else (scored[0] if scored else None)
        compatible_candidates = [c for c in by_score if c.pack_compatible and c.total_score >= mcfg.ambiguous_threshold]

        if compatible_candidates:
            top = compatible_candidates[0]
            runner_up = compatible_candidates[1] if len(compatible_candidates) > 1 else None

            if top.total_score >= mcfg.auto_match_threshold:
                if runner_up and (top.total_score - runner_up.total_score) < mcfg.tie_margin:
                    llm_pick = _llm_tie_breaker(farmer, compatible_candidates[: mcfg.top_k], config)
                    if llm_pick is not None:
                        results.append(
                            MatchResult(
                                farmer_item=farmer,
                                decision=MatchDecision.AUTO_MATCH,
                                matched_sku=llm_pick.sku,
                                score=llm_pick.total_score,
                                match_method="llm_tie_breaker",
                                pack_match_source=llm_pick.pack_match_source,
                                reason="Disambiguated close candidates via LLM tie-breaker.",
                                candidates=top_candidates,
                            )
                        )
                    else:
                        results.append(
                            MatchResult(
                                farmer_item=farmer,
                                decision=MatchDecision.AMBIGUOUS_REVIEW,
                                score=top.total_score,
                                match_method="fuzzy_tie",
                                reason=(
                                    f"MULTIPLE_CLOSE_CANDIDATES: Top candidates "
                                    f"row {top.sku.row_number} ({top.total_score:.1f}) and "
                                    f"row {runner_up.sku.row_number} ({runner_up.total_score:.1f}) "
                                    f"within tie_margin={mcfg.tie_margin}."
                                ),
                                candidates=top_candidates,
                            )
                        )
                else:
                    method = "deterministic" if top.name_score >= 95.0 else "fuzzy"
                    results.append(
                        MatchResult(
                            farmer_item=farmer,
                            decision=MatchDecision.AUTO_MATCH,
                            matched_sku=top.sku,
                            score=top.total_score,
                            match_method=method,
                            pack_match_source=top.pack_match_source,
                            reason=f"Matched row {top.sku.row_number} ({top.pack_reason}).",
                            candidates=top_candidates,
                        )
                    )
                continue

            # Medium-confidence pack-compatible candidate
            llm_pick = _llm_tie_breaker(farmer, compatible_candidates[: mcfg.top_k], config)
            if llm_pick is not None:
                results.append(
                    MatchResult(
                        farmer_item=farmer,
                        decision=MatchDecision.AUTO_MATCH,
                        matched_sku=llm_pick.sku,
                        score=llm_pick.total_score,
                        match_method="llm_tie_breaker",
                        pack_match_source=llm_pick.pack_match_source,
                        reason="Confirmed medium-confidence match via LLM tie-breaker.",
                        candidates=top_candidates,
                    )
                )
            else:
                results.append(
                    MatchResult(
                        farmer_item=farmer,
                        decision=MatchDecision.AMBIGUOUS_REVIEW,
                        score=top.total_score,
                        match_method="fuzzy_medium",
                        reason=(
                            f"MEDIUM_CONFIDENCE: Best candidate row {top.sku.row_number} "
                            f"scored {top.total_score:.1f} (< {mcfg.auto_match_threshold})."
                        ),
                        candidates=top_candidates,
                    )
                )
            continue

        # No pack-compatible candidate cleared ambiguous_threshold; check for name match with variant/pack conflict
        if by_score and best_overall and best_overall.total_score >= mcfg.ambiguous_threshold:
            variant_summary = ", ".join(
                f"row {c.sku.row_number} ({c.sku.quantity} {c.sku.unit})"
                for c in by_score[:3]
                if c.total_score >= mcfg.ambiguous_threshold
            )
            results.append(
                MatchResult(
                    farmer_item=farmer,
                    decision=MatchDecision.AMBIGUOUS_REVIEW,
                    score=best_overall.total_score,
                    match_method="variant_conflict",
                    reason=(
                        f"VARIANT_PACK_MISMATCH: Product name matched '{best_overall.sku.parent_product_name}' "
                        f"({best_overall.total_score:.1f}), but Farmer pack {farmer.pack_size:g} {farmer.unit} "
                        f"conflicts with catalog variants [{variant_summary}]."
                    ),
                    candidates=by_score[: mcfg.top_k],
                )
            )
            continue

        # Below threshold: optional LLM check on top lexical candidates before marking UNMATCHED
        llm_pick = _llm_tie_breaker(farmer, by_score[: mcfg.top_k], config) if by_score else None
        if llm_pick is not None:
            results.append(
                MatchResult(
                    farmer_item=farmer,
                    decision=MatchDecision.AUTO_MATCH,
                    matched_sku=llm_pick.sku,
                    score=llm_pick.total_score,
                    match_method="llm_semantic",
                    pack_match_source=llm_pick.pack_match_source,
                    reason="Semantic match confirmed via LLM.",
                    candidates=top_candidates,
                )
            )
        else:
            all_by_score = sorted(scored, key=lambda c: (c.total_score, c.name_score), reverse=True)
            top_unmatched = all_by_score[: mcfg.top_k]
            results.append(
                MatchResult(
                    farmer_item=farmer,
                    decision=MatchDecision.UNMATCHED,
                    score=top_unmatched[0].total_score if top_unmatched else 0.0,
                    match_method="none",
                    reason="No catalog SKU met matching and category/pack compatibility thresholds.",
                    candidates=top_unmatched,
                )
            )

    return results
