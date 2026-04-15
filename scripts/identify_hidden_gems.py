"""
Identify 'hidden gem' nonprofits from ``features.csv`` + ``resilience_scores.csv``,
with context from ``cleaned_panel.csv``.

Peer percentiles use ``(peer_group, FiscalYear)`` pools so comparisons stay in the
same fiscal year.

Efficiency screen (top quartile within ``peer_group`` × fiscal year), in order:
``program_efficiency`` from features if present; else ``norm_efficiency`` from
resilience scores if present; else **``ProgramRevenue / TotalRevenue``** from the
panel (mission-aligned revenue share) when Part IX program data are missing.

``impact_per_dollar`` is ``ProgramExpenses / TotalRevenue`` when ``ProgramExpenses``
exists on the panel; otherwise it is derived as
``program_efficiency * TotalExpenses / TotalRevenue`` (same ratio if efficiency is
program expenses / total expenses).

Run::

    python scripts/identify_hidden_gems.py
"""

from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import pandas as pd

FEATURES_REL = Path("data/processed/features.csv")
RESILIENCE_REL = Path("data/processed/resilience_scores.csv")
PANEL_REL = Path("data/processed/cleaned_panel.csv")
OUTPUT_REL = Path("outputs/hidden_gems.csv")

MIN_FILING_YEARS = 5
EPS_MEAN_GROWTH = 1e-6


def project_root() -> Path:
    return Path(__file__).resolve().parent.parent


def format_revenue_short(x: object) -> str:
    if x is None or (isinstance(x, float) and (np.isnan(x) or not np.isfinite(x))):
        return "unknown"
    try:
        xv = float(x)
    except (TypeError, ValueError):
        return "unknown"
    ax = abs(xv)
    if ax >= 1_000_000:
        return f"{xv / 1_000_000:.1f}M"
    if ax >= 1_000:
        return f"{xv / 1_000:.0f}k"
    return f"{xv:.0f}"


def build_narrative(row: pd.Series) -> str:
    ntee = row.get("NTEEcc")
    if pd.isna(ntee) or str(ntee).strip() == "":
        ntee_str = "nonprofit"
    else:
        ntee_str = str(ntee).strip()
    st = row.get("State")
    if pd.isna(st) or str(st).strip() == "":
        st_str = "its state"
    else:
        st_str = str(st).strip()
    rev_s = format_revenue_short(row.get("TotalRevenue"))
    return (
        f"High-efficiency {ntee_str} org in {st_str} growing steadily "
        f"on a lean ${rev_s} budget"
    )


def consistency_score_from_growth(growth_series: pd.Series) -> float:
    """1 - std(g)/|mean(g)| over non-null 3yr CAGRs for the EIN; needs >= 2 points."""
    g = pd.to_numeric(growth_series, errors="coerce").dropna()
    if len(g) < 2:
        return np.nan
    mu = float(g.mean())
    sd = float(g.std(ddof=1))
    if not np.isfinite(mu) or not np.isfinite(sd) or abs(mu) < EPS_MEAN_GROWTH:
        return np.nan
    return float(1.0 - (sd / abs(mu)))


def main() -> int:
    root = project_root()
    feat_path = root / FEATURES_REL
    res_path = root / RESILIENCE_REL
    panel_path = root / PANEL_REL
    out_path = root / OUTPUT_REL

    for p in (feat_path, res_path, panel_path):
        if not p.is_file():
            print(f"Missing required file: {p}", file=sys.stderr)
            return 1

    feat = pd.read_csv(feat_path, low_memory=False)
    feat["FiscalYear"] = pd.to_numeric(feat["FiscalYear"], errors="coerce")
    feat["program_efficiency"] = pd.to_numeric(feat["program_efficiency"], errors="coerce")
    feat["revenue_growth_3yr"] = pd.to_numeric(feat["revenue_growth_3yr"], errors="coerce")

    res = pd.read_csv(res_path, low_memory=False)
    res["norm_efficiency"] = pd.to_numeric(res["norm_efficiency"], errors="coerce")
    panel = pd.read_csv(panel_path, low_memory=False)
    panel["FiscalYear"] = pd.to_numeric(panel["FiscalYear"], errors="coerce")

    # Join revenue components from the cleaned panel. (features.csv now includes TotalRevenue,
    # but we still need ProgramRevenue and we prefer the panel's numeric coercion if present.)
    rev_panel = panel[["EIN", "FiscalYear", "TotalRevenue", "ProgramRevenue"]].copy()
    rev_panel["TotalRevenue"] = pd.to_numeric(rev_panel["TotalRevenue"], errors="coerce")
    rev_panel["ProgramRevenue"] = pd.to_numeric(rev_panel["ProgramRevenue"], errors="coerce")
    rev_panel = rev_panel.drop_duplicates(subset=["EIN", "FiscalYear"], keep="last")

    feat = feat.merge(
        rev_panel,
        on=["EIN", "FiscalYear"],
        how="left",
        validate="many_to_one",
        suffixes=("", "_panel"),
    )
    if "TotalRevenue_panel" in feat.columns:
        feat["TotalRevenue"] = pd.to_numeric(feat["TotalRevenue"], errors="coerce").combine_first(
            pd.to_numeric(feat["TotalRevenue_panel"], errors="coerce")
        )
        feat = feat.drop(columns=["TotalRevenue_panel"])

    tr_m = pd.to_numeric(feat["TotalRevenue"], errors="coerce")
    pr_m = pd.to_numeric(feat["ProgramRevenue"], errors="coerce")
    feat["program_revenue_share"] = np.where(
        tr_m.notna() & (tr_m > 0) & pr_m.notna(),
        (pr_m / tr_m).clip(0.0, 1.0),
        np.nan,
    )

    # --- 5+ filing years ---
    year_counts = feat.groupby("EIN", sort=False)["FiscalYear"].nunique()
    eligible = year_counts[year_counts >= MIN_FILING_YEARS].index

    # --- Peer × FY percentile thresholds ---
    def q25(s: pd.Series) -> float:
        return float(s.quantile(0.25))

    def q75_eff(s: pd.Series) -> float:
        if s.notna().sum() == 0:
            return np.nan
        return float(s.quantile(0.75))

    use_raw_eff = feat["program_efficiency"].notna().any()
    feat = feat.merge(res[["EIN", "norm_efficiency"]], on="EIN", how="left")
    feat["norm_efficiency"] = pd.to_numeric(feat["norm_efficiency"], errors="coerce")

    if use_raw_eff:
        eff_col = "program_efficiency"
        eff_source = "program_efficiency"
    elif feat["norm_efficiency"].notna().any():
        # From resilience score construction (0–1 within peer); often NaN when efficiency was missing.
        eff_col = "norm_efficiency"
        eff_source = "norm_efficiency_resilience"
    else:
        # Mission-aligned revenue share as a stand-in when Part IX program expenses are unavailable.
        eff_col = "program_revenue_share"
        eff_source = "program_revenue_share_panel"

    pct = (
        feat.groupby(["peer_group", "FiscalYear"], sort=False)
        .agg(_rev_q25=("TotalRevenue", q25), _eff_q75=(eff_col, q75_eff))
        .reset_index()
    )

    idx = feat.groupby("EIN", sort=False)["FiscalYear"].idxmax()
    latest = feat.loc[idx].copy()
    latest = latest[latest["EIN"].isin(eligible)]

    latest = latest.merge(pct, on=["peer_group", "FiscalYear"], how="left")

    cond_rev = latest["TotalRevenue"] <= latest["_rev_q25"]
    eff_vals = pd.to_numeric(latest[eff_col], errors="coerce")
    cond_eff = eff_vals.notna() & (eff_vals >= latest["_eff_q75"])
    cond_growth = latest["revenue_growth_3yr"] > 0

    latest = latest.merge(res[["EIN", "tier"]], on="EIN", how="left")
    cond_res = latest["tier"].isin(["Green", "Yellow"])

    gems = latest.loc[cond_rev & cond_eff & cond_growth & cond_res].copy()

    # --- Panel fields for latest (EIN, FiscalYear) ---
    panel_keys = panel.merge(
        gems[["EIN", "FiscalYear"]].drop_duplicates(),
        on=["EIN", "FiscalYear"],
        how="inner",
    )
    usecols = [
        "EIN",
        "FiscalYear",
        "OrganizationName",
        "State",
        "NTEEcc",
        "TotalRevenue",
        "TotalExpenses",
    ]
    if "ProgramExpenses" in panel.columns:
        usecols.append("ProgramExpenses")
    panel_keys = panel_keys[[c for c in usecols if c in panel_keys.columns]]

    gems = gems.merge(panel_keys, on=["EIN", "FiscalYear"], how="left", suffixes=("", "_p"))
    for col in ("TotalRevenue", "TotalExpenses"):
        c2 = f"{col}_p"
        if c2 in gems.columns:
            gems[col] = gems[c2].combine_first(gems[col])
            gems = gems.drop(columns=[c2])

    # impact_per_dollar = PEP/TR; if PEP missing but raw program_efficiency exists,
    # (PEP/TEXP)*(TEXP/TR). norm_efficiency is not PEP/TEXP — do not use it here.
    tr = pd.to_numeric(gems["TotalRevenue"], errors="coerce")
    texp = pd.to_numeric(gems["TotalExpenses"], errors="coerce")
    if "ProgramExpenses" in gems.columns:
        pe = pd.to_numeric(gems["ProgramExpenses"], errors="coerce")
        imp = np.where(tr.notna() & (tr != 0) & pe.notna(), pe / tr, np.nan)
    else:
        imp = np.full(len(gems), np.nan)
    if use_raw_eff:
        raw_eff = pd.to_numeric(gems["program_efficiency"], errors="coerce")
        need_imp = np.isnan(imp) & tr.notna() & (tr != 0) & raw_eff.notna() & texp.notna()
        imp = np.where(need_imp, (raw_eff * texp) / tr, imp)
    gems["impact_per_dollar"] = imp

    # consistency_score per EIN (all years in features)
    cons_map = feat.groupby("EIN", sort=False)["revenue_growth_3yr"].apply(
        consistency_score_from_growth
    )
    gems["consistency_score"] = gems["EIN"].map(cons_map)

    gems["narrative"] = gems.apply(build_narrative, axis=1)

    def _col(name: str) -> pd.Series:
        if name in gems.columns:
            return gems[name]
        return pd.Series(pd.NA, index=gems.index)

    out = pd.DataFrame(
        {
            "EIN": gems["EIN"],
            "FiscalYear": gems["FiscalYear"],
            "OrganizationName": _col("OrganizationName"),
            "State": _col("State"),
            "NTEEcc": _col("NTEEcc"),
            "peer_group": gems["peer_group"],
            "TotalRevenue": pd.to_numeric(gems["TotalRevenue"], errors="coerce"),
            "program_efficiency": pd.to_numeric(gems[eff_col], errors="coerce"),
            "efficiency_metric_used": eff_source,
            "revenue_growth_3yr": gems["revenue_growth_3yr"],
            "resilience_tier": gems["tier"],
            "impact_per_dollar": gems["impact_per_dollar"],
            "consistency_score": gems["consistency_score"],
            "narrative": gems["narrative"],
        }
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out.to_csv(out_path, index=False)

    print(f"Hidden gems: {len(out):,} -> {out_path}")
    if len(out) == 0:
        print(
            "No rows matched all criteria. With this panel, low-revenue orgs (bottom "
            "quartile) rarely also show positive 3y CAGR and Green/Yellow resilience; "
            "check overlaps or relax assumptions if you expected matches.",
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
