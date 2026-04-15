"""
Engineer panel features from ``data/processed/cleaned_panel.csv`` and write
``data/processed/features.csv`` (one row per EIN per fiscal year). Passes through
``TotalRevenue`` from the panel for joins and dashboards.

Run from repo root::

    python scripts/engineer_features.py
"""

from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import pandas as pd

INPUT_REL = Path("data/processed/cleaned_panel.csv")
OUTPUT_REL = Path("data/processed/features.csv")


def project_root() -> Path:
    return Path(__file__).resolve().parent.parent


def safe_divide(num: pd.Series, den: pd.Series) -> pd.Series:
    """Divide elementwise; return NaN where denominator is 0, NaN, or non-finite."""
    num = pd.to_numeric(num, errors="coerce")
    den = pd.to_numeric(den, errors="coerce")
    out = num / den
    bad = den.eq(0) | den.isna() | ~np.isfinite(den)
    out = out.astype("float64")
    out.loc[bad] = np.nan
    return out


def feature_cash_runway_months(df: pd.DataFrame) -> pd.Series:
    """
    Months of expenses covered by balance-sheet cushion at current spending rate.

    ``NetAssets / (TotalExpenses / 12)`` == ``NetAssets * 12 / TotalExpenses``.
    Interpretation: if spending continued at the reported annual expense level,
    how many months could net assets cover? Only meaningful when expenses are
    positive; we do not treat zero expenses as infinite runway (undefined).
    """
    exp = pd.to_numeric(df["TotalExpenses"], errors="coerce")
    na = pd.to_numeric(df["NetAssets"], errors="coerce")
    monthly = exp / 12.0
    return safe_divide(na, monthly)


def feature_revenue_concentration(df: pd.DataFrame) -> pd.Series:
    """
    Share of total revenue from government grants.

    This is **not** the literal "largest single funder" (that would need Schedule B
    or grant-level detail); it measures reliance on government grants as one major
    concentration risk. Undefined when ``TotalRevenue`` is 0 or missing.
    """
    return safe_divide(
        pd.to_numeric(df["GovernmentGrants"], errors="coerce"),
        pd.to_numeric(df["TotalRevenue"], errors="coerce"),
    )


def feature_program_efficiency(df: pd.DataFrame) -> pd.Series:
    """
    Program expenses / total expenses (Charity Navigator–style program ratio).

    ``cleaned_panel.csv`` does not include Part IX program-service expenses from
    the 990. Harmonized PZ Core also omits a consistent program-expense total for
    recent years, so this column is **all NaN** unless you add a ``ProgramExpenses``
    column to the panel upstream.
    """
    if "ProgramExpenses" in df.columns:
        return safe_divide(
            pd.to_numeric(df["ProgramExpenses"], errors="coerce"),
            pd.to_numeric(df["TotalExpenses"], errors="coerce"),
        )
    return pd.Series(np.nan, index=df.index, dtype="float64")


def feature_revenue_growth_3yr_cagr(df: pd.DataFrame) -> pd.Series:
    """
    Compound annual growth rate of ``TotalRevenue`` over the prior 3 calendar tax
    years for the same EIN: ``(R_t / R_{t-3}) ** (1/3) - 1``.

    Requires an exact match on ``FiscalYear == t`` and ``t-3`` for that EIN
    (non-consecutive filings yield NaN). Non-positive starting revenue makes
    CAGR undefined for our purposes, so those rows are NaN.
    """
    w = df[["EIN", "FiscalYear", "TotalRevenue"]].copy()
    fy = pd.to_numeric(w["FiscalYear"], errors="coerce")
    r_now = pd.to_numeric(w["TotalRevenue"], errors="coerce")
    # One revenue value per (EIN, FY); ``last`` is deterministic if duplicates exist.
    rev_map = w.assign(_FY=fy, _TR=r_now).groupby(["EIN", "_FY"], sort=False)["_TR"].last()
    lag_mi = pd.MultiIndex.from_arrays([w["EIN"], fy - 3])
    r_lag = pd.Series(rev_map.reindex(lag_mi).to_numpy(), index=df.index, dtype="float64")
    ratio = safe_divide(r_now, r_lag)
    valid = (
        r_lag.notna()
        & (r_lag > 0)
        & r_now.notna()
        & ratio.notna()
        & np.isfinite(ratio)
        & (ratio >= 0)
    )
    out = pd.Series(np.nan, index=df.index, dtype="float64")
    out.loc[valid] = np.power(ratio[valid], 1.0 / 3.0) - 1.0
    return out


def feature_revenue_diversity_herfindahl(df: pd.DataFrame) -> pd.Series:
    """
    Herfindahl–Hirschman–style concentration on the revenue mix.

    We use **four** shares that partition ``TotalRevenue``: government grants,
    contributions, program revenue, and a residual ``other`` (everything else).
    Shares are clipped at 0; if the three reported streams sum above ``TR``,
    ``other`` is 0. ``H = sum(s_i^2)`` in [1/n, 1]; **lower** means more balanced
    mix (higher effective number of "equal" sources). Undefined if ``TR <= 0``.
    """
    tr = pd.to_numeric(df["TotalRevenue"], errors="coerce")
    g = pd.to_numeric(df["GovernmentGrants"], errors="coerce").fillna(0).clip(lower=0)
    c = pd.to_numeric(df["TotalContributions"], errors="coerce").fillna(0).clip(lower=0)
    p = pd.to_numeric(df["ProgramRevenue"], errors="coerce").fillna(0).clip(lower=0)

    other = tr - g - c - p
    other = other.where(other.notna(), np.nan)
    other = other.clip(lower=0)

    out = pd.Series(np.nan, index=df.index, dtype="float64")
    ok = tr.notna() & (tr > 0)
    if not ok.any():
        return out

    tg = (g / tr).where(ok)
    tc = (c / tr).where(ok)
    tp = (p / tr).where(ok)
    to = (other / tr).where(ok)
    h = tg**2 + tc**2 + tp**2 + to**2
    out.loc[ok] = h.loc[ok]
    return out


def feature_size_band(df: pd.DataFrame) -> pd.Series:
    """
    Revenue-based size tiers for peer grouping (nonprofit common cutoffs, arbitrary
    but stable for segmentation).
    """
    r = pd.to_numeric(df["TotalRevenue"], errors="coerce")
    band = pd.Series(pd.NA, index=df.index, dtype="string")
    band = band.mask(r.notna() & (r < 500_000), "small")
    band = band.mask(r.notna() & (r >= 500_000) & (r < 5_000_000), "mid")
    band = band.mask(r.notna() & (r >= 5_000_000), "large")
    return band


def feature_peer_group(df: pd.DataFrame, size_band: pd.Series) -> pd.Series:
    """
    Coarse peer key: geography (state) + NTEE major (first character of common
    code) + size tier. Missing state or NTEE uses placeholders so keys remain
    joinable.
    """
    st = df["State"].astype("string").str.strip().str.upper().fillna("NA")
    st = st.replace("", "NA").str.slice(0, 2)

    ntee = df["NTEEcc"].astype("string").str.strip().str.upper()
    major = ntee.str[0].fillna("?")
    major = major.replace("", "?")

    peer = st + "_" + major + "_" + size_band.astype("string")
    return peer


def main() -> int:
    root = project_root()
    in_path = root / INPUT_REL
    out_path = root / OUTPUT_REL
    if not in_path.is_file():
        print(f"Missing input: {in_path}", file=sys.stderr)
        return 1

    df = pd.read_csv(in_path, low_memory=False)
    n_in = len(df)

    # --- Features (comments above document business logic) ---
    size_band = feature_size_band(df)
    out_df = pd.DataFrame(
        {
            "EIN": df["EIN"],
            "FiscalYear": df["FiscalYear"],
            "TotalRevenue": pd.to_numeric(df["TotalRevenue"], errors="coerce"),
            "cash_runway_months": feature_cash_runway_months(df),
            "revenue_concentration": feature_revenue_concentration(df),
            "program_efficiency": feature_program_efficiency(df),
            "revenue_growth_3yr": feature_revenue_growth_3yr_cagr(df),
            "revenue_diversity_index": feature_revenue_diversity_herfindahl(df),
            "size_band": size_band,
            "peer_group": feature_peer_group(df, size_band),
        }
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_df.to_csv(out_path, index=False)

    print(f"Read {n_in:,} rows from {in_path}")
    print(f"Wrote {len(out_df):,} rows -> {out_path}")
    print("\nNon-null counts (feature columns):")
    for col in out_df.columns:
        if col in ("EIN", "FiscalYear", "size_band", "peer_group"):
            nn = out_df[col].notna().sum()
        else:
            nn = pd.to_numeric(out_df[col], errors="coerce").notna().sum()
        print(f"  {col}: {nn:,}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
