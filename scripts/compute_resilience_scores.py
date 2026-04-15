"""
Build a composite resilience score per EIN using the **most recent** fiscal year
row in ``data/processed/features.csv``, with min–max normalization **within**
``peer_group``. Writes ``data/processed/resilience_scores.csv`` and prints (and
saves) a tier summary by State × size_band.

Run from repo root::

    python scripts/compute_resilience_scores.py
"""

from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import pandas as pd

FEATURES_REL = Path("data/processed/features.csv")
OUTPUT_REL = Path("data/processed/resilience_scores.csv")
SUMMARY_REL = Path("data/processed/resilience_tier_summary_by_state_size.csv")

WEIGHTS = {
    "cash_runway": 0.35,
    "diversity": 0.25,
    "efficiency": 0.25,
    "growth": 0.15,
}

NORM_COL_MAP = {
    "cash_runway": "cash_runway_months_capped24",
    "efficiency": "program_efficiency",
    "diversity": "revenue_diversity_index",
    "growth": "revenue_growth_3yr_clipped",
}


def project_root() -> Path:
    return Path(__file__).resolve().parent.parent


def parse_state_from_peer(peer: str) -> str:
    """``peer_group`` is ``{State}_{NTEE_major}_{size_band}`` (see engineer_features)."""
    if peer is None or (isinstance(peer, float) and np.isnan(peer)):
        return "NA"
    s = str(peer).strip()
    if not s:
        return "NA"
    return s.split("_", 1)[0].strip().upper() or "NA"


def group_min_max(series: pd.Series) -> pd.Series:
    """
    Min–max to [0, 1] within a group. Constant or all-NaN groups → 0.5 (neutral).
    """
    gmin = series.min()
    gmax = series.max()
    if series.isna().all():
        return pd.Series(np.nan, index=series.index, dtype="float64")
    if pd.isna(gmin) or pd.isna(gmax):
        return pd.Series(np.nan, index=series.index, dtype="float64")
    if not np.isfinite(gmin) or not np.isfinite(gmax) or abs(gmax - gmin) < 1e-15:
        return pd.Series(0.5, index=series.index, dtype="float64")
    out = (series - gmin) / (gmax - gmin)
    return out.clip(0.0, 1.0)


def weighted_score_row(
    vals: np.ndarray,
    weights: np.ndarray,
) -> float:
    """Weighted average using only non-NaN components; weights renormalized to sum to 1."""
    mask = np.isfinite(vals)
    if not mask.any():
        return np.nan
    w = weights[mask]
    v = vals[mask]
    w = w / w.sum()
    return float(np.dot(v, w))


def assign_tier(score: object) -> object:
    if score is None or (isinstance(score, (float, np.floating)) and (not np.isfinite(score))):
        return pd.NA
    try:
        s = float(score)
    except (TypeError, ValueError):
        return pd.NA
    if np.isnan(s):
        return pd.NA
    if s >= 0.65:
        return "Green"
    if s < 0.35:
        return "Red"
    return "Yellow"


def main() -> int:
    root = project_root()
    feat_path = root / FEATURES_REL
    out_path = root / OUTPUT_REL
    summary_path = root / SUMMARY_REL

    if not feat_path.is_file():
        print(f"Missing {feat_path}", file=sys.stderr)
        return 1

    df = pd.read_csv(feat_path, low_memory=False)
    df["FiscalYear"] = pd.to_numeric(df["FiscalYear"], errors="coerce")

    # Most recent fiscal year per EIN (max FY; tie-break arbitrary but stable)
    idx = df.groupby("EIN", sort=False)["FiscalYear"].idxmax()
    recent = df.loc[idx].copy()

    # --- Pre-transforms (business rules before peer-group scaling) ---
    recent["cash_runway_months_capped24"] = pd.to_numeric(
        recent["cash_runway_months"], errors="coerce"
    ).clip(upper=24.0)

    recent["revenue_growth_3yr_clipped"] = pd.to_numeric(
        recent["revenue_growth_3yr"], errors="coerce"
    ).clip(lower=-0.5, upper=1.0)

    recent["State"] = recent["peer_group"].map(parse_state_from_peer)

    # --- Min–max within peer_group ---
    norm_out: dict[str, pd.Series] = {}
    for key, col in NORM_COL_MAP.items():
        normed = recent.groupby("peer_group", sort=False)[col].transform(group_min_max)
        norm_out[f"norm_{key}"] = normed

    for k, s in norm_out.items():
        recent[k] = s

    # --- Weighted composite (reweight if some norms are NaN) ---
    w_vec = np.array(
        [
            WEIGHTS["cash_runway"],
            WEIGHTS["diversity"],
            WEIGHTS["efficiency"],
            WEIGHTS["growth"],
        ],
        dtype="float64",
    )
    norm_mat = np.column_stack(
        [
            recent["norm_cash_runway"].to_numpy(),
            recent["norm_diversity"].to_numpy(),
            recent["norm_efficiency"].to_numpy(),
            recent["norm_growth"].to_numpy(),
        ]
    )
    scores = np.array(
        [weighted_score_row(norm_mat[i], w_vec) for i in range(len(recent))],
        dtype="float64",
    )
    recent["composite_score"] = scores
    recent["tier"] = recent["composite_score"].apply(assign_tier)

    # --- Output columns ---
    out_cols = [
        "EIN",
        "FiscalYear",
        "State",
        "size_band",
        "peer_group",
        "cash_runway_months_capped24",
        "revenue_growth_3yr_clipped",
        "norm_cash_runway",
        "norm_diversity",
        "norm_efficiency",
        "norm_growth",
        "composite_score",
        "tier",
    ]
    out_df = recent[out_cols].copy()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_df.to_csv(out_path, index=False)

    print(f"Wrote {len(out_df):,} rows (one per EIN, latest FY) -> {out_path}")

    # --- Summary: tier counts by State × size_band ---
    summ = (
        out_df.groupby(["State", "size_band", "tier"], dropna=False)
        .size()
        .reset_index(name="count")
    )
    summary_path.parent.mkdir(parents=True, exist_ok=True)
    summ.to_csv(summary_path, index=False)
    print(f"Wrote summary -> {summary_path}")

    # Pivot for readable console output (tiers as columns)
    pivot = summ.pivot_table(
        index=["State", "size_band"],
        columns="tier",
        values="count",
        aggfunc="sum",
        fill_value=0,
    )
    for col in ("Green", "Yellow", "Red"):
        if col not in pivot.columns:
            pivot[col] = 0
    pivot = pivot[["Green", "Yellow", "Red"]].astype(int)
    pivot["Total"] = pivot.sum(axis=1)
    print("\n=== Tier counts by State and size_band ===\n")
    with pd.option_context("display.max_rows", 200, "display.width", 120):
        print(pivot.to_string())

    n_tiered = out_df["tier"].notna().sum()
    print(
        f"\nEINs with numeric composite (and tier): {n_tiered:,} / {len(out_df):,} "
        f"(remaining NaN composite -> NaN tier)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
