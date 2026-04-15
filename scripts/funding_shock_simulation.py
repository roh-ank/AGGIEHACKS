"""
Funding shock simulation on the cleaned panel (most recent fiscal year per EIN).

Interprets post-shock runway as: after one year at the shocked revenue level (with
expenses held at reported ``TotalExpenses``), the implied cushion in **months** at
that expense run-rate is::

    (NetAssets + remaining_annual_revenue - TotalExpenses) / (TotalExpenses / 12)

So the numerator is an end-of-year-style **dollar surplus position** (balance sheet
plus operating result under the scenario); dividing by average monthly expense turns
it into months of coverage. Undefined when ``TotalExpenses`` is missing or <= 0.

Outputs a wide Tableau-ready CSV under ``outputs/shock_simulation.csv``.

Run from repo root::

    python scripts/funding_shock_simulation.py
"""

from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import pandas as pd

PANEL_REL = Path("data/processed/cleaned_panel.csv")
OUTPUT_REL = Path("outputs/shock_simulation.csv")


def project_root() -> Path:
    return Path(__file__).resolve().parent.parent


def size_band_from_revenue(revenue: pd.Series) -> pd.Series:
    r = pd.to_numeric(revenue, errors="coerce")
    band = pd.Series(pd.NA, index=revenue.index, dtype="string")
    band = band.mask(r.notna() & (r < 500_000), "small")
    band = band.mask(r.notna() & (r >= 500_000) & (r < 5_000_000), "mid")
    band = band.mask(r.notna() & (r >= 5_000_000), "large")
    return band


def peer_group(df: pd.DataFrame, size_band: pd.Series) -> pd.Series:
    st = df["State"].astype("string").str.strip().str.upper().fillna("NA")
    st = st.replace("", "NA").str.slice(0, 2)
    ntee = df["NTEEcc"].astype("string").str.strip().str.upper().fillna("")
    major = ntee.str[0].replace("", "?")
    return st + "_" + major + "_" + size_band.astype("string")


def runway_months(
    net_assets: pd.Series,
    remaining_revenue: pd.Series,
    total_expenses: pd.Series,
) -> pd.Series:
    na = pd.to_numeric(net_assets, errors="coerce")
    rev = pd.to_numeric(remaining_revenue, errors="coerce")
    exp = pd.to_numeric(total_expenses, errors="coerce")
    monthly = exp / 12.0
    surplus = na + rev - exp
    out = surplus / monthly
    bad = exp.isna() | (exp <= 0) | ~np.isfinite(exp)
    out = out.astype("float64")
    out.loc[bad] = np.nan
    return out


def classify_outcome(runway_months: pd.Series) -> pd.Series:
    """
    Stable > 12 months; At Risk between 3 and 12 months (inclusive); Critical below 3.
    Non-finite runway -> missing outcome.
    """
    r = pd.to_numeric(runway_months, errors="coerce")
    out = pd.Series(pd.NA, index=r.index, dtype="string")
    ok = r.notna() & np.isfinite(r)
    out = out.mask(ok & (r > 12), "Stable")
    out = out.mask(ok & (r >= 3) & (r <= 12), "At Risk")
    out = out.mask(ok & (r < 3), "Critical")
    return out


def main() -> int:
    root = project_root()
    panel_path = root / PANEL_REL
    out_path = root / OUTPUT_REL

    if not panel_path.is_file():
        print(f"Missing {panel_path}", file=sys.stderr)
        return 1

    df = pd.read_csv(panel_path, low_memory=False)
    df["FiscalYear"] = pd.to_numeric(df["FiscalYear"], errors="coerce")

    idx = df.groupby("EIN", sort=False)["FiscalYear"].idxmax()
    recent = df.loc[idx].copy()

    tr = pd.to_numeric(recent["TotalRevenue"], errors="coerce")
    gg = pd.to_numeric(recent["GovernmentGrants"], errors="coerce").fillna(0.0)
    tc = pd.to_numeric(recent["TotalContributions"], errors="coerce").fillna(0.0)

    rev_a = tr - 0.30 * gg
    rev_b = tr - 0.50 * tc
    rev_c = tr - 0.30 * gg - 0.50 * tc

    na = recent["NetAssets"]
    exp = recent["TotalExpenses"]

    baseline_r = runway_months(na, tr, exp)
    r_a = runway_months(na, rev_a, exp)
    r_b = runway_months(na, rev_b, exp)
    r_c = runway_months(na, rev_c, exp)

    sb = size_band_from_revenue(tr)
    pg = peer_group(recent, sb)

    wide = pd.DataFrame(
        {
            "EIN": recent["EIN"],
            "OrgName": recent["OrganizationName"],
            "State": recent["State"],
            "peer_group": pg,
            "baseline_runway": baseline_r,
            "scenarioA_runway": r_a,
            "scenarioB_runway": r_b,
            "scenarioC_runway": r_c,
            "scenarioA_outcome": classify_outcome(r_a),
            "scenarioB_outcome": classify_outcome(r_b),
            "scenarioC_outcome": classify_outcome(r_c),
        }
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wide.to_csv(out_path, index=False)

    print(f"Wrote {len(wide):,} rows (latest FY per EIN) -> {out_path}")
    for col in ["scenarioA_outcome", "scenarioB_outcome", "scenarioC_outcome"]:
        print(f"\n{col} value counts:")
        print(wide[col].value_counts(dropna=False).to_string())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
