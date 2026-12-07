"""Intelligent product matching using RapidFuzz name similarity and pack-size/unit normalization."""

from __future__ import annotations

from dataclasses import dataclass

from rapidfuzz import fuzz

from src.utils import normalize_aliases, normalize_name
from src.validator import CatalogueRecord, FarmerRecord


@dataclass
class MatchConfig:
    high_threshold: float = 85.0
    medium_threshold: float = 65.0
    competing_margin: float = 5.0


@dataclass
class MatchResult:
    status: str  # "matched" | "ambiguous" | "unmatched"
    farmer: FarmerRecord
    matched_catalogue: CatalogueRecord | None = None
    score: float = 0.0
    method: str = ""
    candidates: list[tuple[float, CatalogueRecord]] | None = None
    reason: str = ""


def score_name_similarity(farmer_norm: str, product_raw: str) -> tuple[float, str]:
    """Score normalized farmer name against catalogue full name and slash-separated aliases."""
    if not farmer_norm or not product_raw:
        return 0.0, ""

    candidates = [normalize_name(product_raw)] + normalize_aliases(product_raw)
    best_score = 0.0
    best_method = ""

    for idx, cand in enumerate(candidates):
        if not cand:
            continue
        if farmer_norm == cand:
            return 100.0, "exact_alias" if idx > 0 else "exact_normalized"

        token_sort = fuzz.token_sort_ratio(farmer_norm, cand)
        token_set = fuzz.token_set_ratio(farmer_norm, cand)
        len_ratio = min(len(farmer_norm), len(cand)) / max(len(farmer_norm), len(cand))

        # Guard against short-token subset false positives (e.g. "beetroot" vs "kanji beetroot drink")
        if len_ratio < 0.45:
            score = token_sort * 0.85
            method = "fuzzy_token_sort_penalized"
        elif token_sort >= token_set * 0.95:
            score = token_sort
            method = "fuzzy_token_sort"
        else:
            score = token_set * 0.95
            method = "fuzzy_token_set"

        if score > best_score:
            best_score = score
            best_method = method

    return round(best_score, 2), best_method


def _packs_match(farmer_pack: tuple[str, float] | None, cat_pack: tuple[str, float] | None) -> bool:
    """Return True if both packs share the same dimension and equivalent normalized size."""
    if not farmer_pack or not cat_pack:
        return False
    return farmer_pack[0] == cat_pack[0] and abs(farmer_pack[1] - cat_pack[1]) <= 1e-3


def match_farmer_record(
    farmer: FarmerRecord,
    catalogue: list[CatalogueRecord],
    config: MatchConfig,
) -> MatchResult:
    """Match a single farmer record against the product catalogue."""
    f_norm = normalize_name(farmer.product_name)
    scored: list[tuple[float, str, CatalogueRecord]] = []

    for cat in catalogue:
        s, method = score_name_similarity(f_norm, cat.parent_name)
        if s >= config.medium_threshold:
            scored.append((s, method, cat))

    if not scored:
        return MatchResult(
            status="unmatched",
            farmer=farmer,
            reason=f"No catalogue product scored >= {config.medium_threshold}",
        )

    scored.sort(key=lambda x: x[0], reverse=True)
    top_score, top_method, _ = scored[0]

    # Medium confidence band -> manual review
    if top_score < config.high_threshold:
        top_cands = [(s, c) for s, _, c in scored[:5]]
        return MatchResult(
            status="ambiguous",
            farmer=farmer,
            score=top_score,
            candidates=top_cands,
            reason=f"Medium confidence ({top_score:.1f} < {config.high_threshold}); requires manual review",
        )

    # Check for competing parent products within margin
    top_parents = {c.parent_name for s, _, c in scored if top_score - s <= config.competing_margin}
    if len(top_parents) > 1:
        competing = [(s, c) for s, _, c in scored if c.parent_name in top_parents]
        return MatchResult(
            status="ambiguous",
            farmer=farmer,
            score=top_score,
            candidates=competing,
            reason=f"Multiple competing parent products within {config.competing_margin} pts",
        )

    # Single parent matched; resolve child variant by pack size & unit
    parent_variants = [(s, c) for s, _, c in scored if c.parent_name in top_parents]
    matching_variants = [(s, c) for s, c in parent_variants if _packs_match(farmer.pack_norm, c.pack_norm)]

    if len(matching_variants) == 1:
        best_s, best_cat = matching_variants[0]
        return MatchResult(
            status="matched",
            farmer=farmer,
            matched_catalogue=best_cat,
            score=best_s,
            method=f"{top_method}+pack_match",
        )

    if len(matching_variants) > 1:
        return MatchResult(
            status="ambiguous",
            farmer=farmer,
            score=top_score,
            candidates=matching_variants,
            reason="Multiple catalogue variants match the same pack size",
        )

    # Parent matched, but pack size/unit did not match any variant
    return MatchResult(
        status="ambiguous",
        farmer=farmer,
        score=top_score,
        candidates=parent_variants,
        reason="Parent product matched, but no matching pack-size/unit variant found",
    )
