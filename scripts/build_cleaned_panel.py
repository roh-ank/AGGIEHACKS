"""
Stack yearly NCCS Core extracts from ``data/raw/``, drop observations covered by
IRS automatic revocation (TEOS bulk list), impute selected flow fields with 0,
and write a panel CSV to ``data/processed/cleaned_panel.csv``.

Revocation bulk file: IRS publishes the automatic revocation list as a ZIP
containing pipe-delimited text. The path ``https://www.irs.gov/pub/irs-teos/``
is not currently reachable (404); this script tries those URLs first, then
falls back to the documented TEOS download:

  https://apps.irs.gov/pub/epostcard/data-download-revocation.zip

Yearly inputs: ``data/raw/nccs_core_501c3_pz_health_efgh_*.csv`` (excludes BMF
and other auxiliary CSVs in ``data/raw/``).
"""

from __future__ import annotations

import io
import re
import sys
import zipfile
from pathlib import Path
from urllib.error import URLError
from urllib.request import Request, urlopen

import pandas as pd

# -----------------------------------------------------------------------------
# Paths & IRS sources
# -----------------------------------------------------------------------------

RAW_GLOB = "irs990_panel_filingyear_*.csv"
OUTPUT_REL = Path("data/processed/cleaned_panel.csv")
REVOCATION_CACHE_NAME = "irs_teos_data-download-revocation.zip"

# User-requested base; individual filenames may be added as IRS publishes them.
IRS_TEOS_PUB_CANDIDATES: tuple[str, ...] = (
    "https://www.irs.gov/pub/irs-teos/data-download-revocation.zip",
    "https://www.irs.gov/pub/irs-teos/revocation.zip",
)
# Documented bulk revocation (TEOS / e-Postcard downloads page).
IRS_REVOCATION_FALLBACK = "https://apps.irs.gov/pub/epostcard/data-download-revocation.zip"

REQUEST_TIMEOUT_SEC = 600
REVOCATION_ZIP_MEMBER = "data-download-revocation.txt"

# Pipe-delimited auto-revocation layout (0-based indices after split on "|"):
# 0=EIN, 9 & 10 = revocation-related dates (DD-MMM-YYYY); use earliest parseable.
REVOC_DATE_IDX = (9, 10)

# Flow amounts: missing often reflects non-reporting on 990-EZ / line blanks;
# treating as 0 is common for revenue/expense aggregates. Not applied to stock.
ZERO_FILL_NUMERIC_COLS: tuple[str, ...] = (
    "TotalRevenue",
    "TotalExpenses",
    "TotalContributions",
    "GovernmentGrants",
    "ProgramRevenue",
)


def project_root() -> Path:
    return Path(__file__).resolve().parent.parent


def discover_yearly_csvs(raw_dir: Path) -> list[Path]:
    paths = sorted(raw_dir.glob(RAW_GLOB))
    if not paths:
        raise FileNotFoundError(
            f"No yearly Core CSVs matching {RAW_GLOB!r} under {raw_dir}. "
            "Run the download scripts first."
        )
    return paths


def normalize_ein(val: object) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    digits = re.sub(r"\D", "", str(val).strip())
    if not digits:
        return ""
    if len(digits) > 9:
        digits = digits[-9:]
    return digits.zfill(9)


def fiscal_year_end(fy: float | int | None) -> pd.Timestamp | pd.NaT:
    """Approximate FY end as calendar year-end (Form 990 tax year convention)."""
    if fy is None or (isinstance(fy, float) and pd.isna(fy)):
        return pd.NaT
    try:
        y = int(fy)
    except (TypeError, ValueError):
        return pd.NaT
    return pd.Timestamp(year=y, month=12, day=31)


def _parse_revocation_dates(parts: list[str]) -> pd.Timestamp | pd.NaT:
    dates: list[pd.Timestamp] = []
    for idx in REVOC_DATE_IDX:
        if idx >= len(parts):
            continue
        raw = (parts[idx] or "").strip()
        if not raw:
            continue
        dt = pd.to_datetime(raw, format="%d-%b-%Y", errors="coerce")
        if pd.notna(dt):
            dates.append(dt)
    if not dates:
        return pd.NaT
    return min(dates)


def download_revocation_zip(dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    urls: list[str] = list(IRS_TEOS_PUB_CANDIDATES) + [IRS_REVOCATION_FALLBACK]
    last_err: Exception | None = None
    for url in urls:
        print(f"  Trying revocation ZIP: {url}")
        try:
            req = Request(url, headers={"User-Agent": "nonprofit-resilience-panel/1.0"})
            with urlopen(req, timeout=REQUEST_TIMEOUT_SEC) as resp:
                data = resp.read()
            dest.write_bytes(data)
            print(f"  Saved {len(data) / 1e6:.1f} MB -> {dest}")
            return
        except (URLError, OSError, ValueError) as e:
            last_err = e
            print(f"    Failed: {e}")
            continue
    raise RuntimeError(f"Could not download IRS revocation ZIP. Last error: {last_err}")


def _merge_rev_dates(
    existing: pd.Timestamp,
    new: pd.Timestamp,
) -> pd.Timestamp:
    e_ok = pd.notna(existing)
    n_ok = pd.notna(new)
    if e_ok and n_ok:
        return min(existing, new)
    if e_ok:
        return existing
    return new


def load_revocation_ein_dates(zip_path: Path) -> pd.DataFrame:
    """
    Returns columns ``ein_norm`` (str), ``revocation_effective`` (datetime64[ns] or NaT).
    EINs with no parseable date still appear with NaT -> caller drops all panel rows
    for that EIN.
    """
    agg: dict[str, pd.Timestamp] = {}
    with zipfile.ZipFile(zip_path) as zf:
        try:
            member = zf.getinfo(REVOCATION_ZIP_MEMBER)
        except KeyError as e:
            raise KeyError(
                f"Expected {REVOCATION_ZIP_MEMBER!r} inside revocation ZIP; "
                f"found: {zf.namelist()[:10]}"
            ) from e
        with zf.open(member) as raw:
            text = io.TextIOWrapper(raw, encoding="latin-1", newline="")
            n_lines = 0
            for i, line in enumerate(text, start=1):
                line = line.strip()
                if not line:
                    continue
                parts = line.split("|")
                if not parts or not parts[0].strip():
                    continue
                ein_norm = normalize_ein(parts[0])
                if len(ein_norm) != 9:
                    continue
                rev = _parse_revocation_dates(parts)
                prev = agg.get(ein_norm, pd.NaT)
                agg[ein_norm] = _merge_rev_dates(prev, rev)
                n_lines = i
                if i % 500_000 == 0:
                    print(f"    ... parsed {i:,} revocation lines, {len(agg):,} distinct EINs")
            print(f"    ... done: {n_lines:,} non-empty lines, {len(agg):,} distinct EINs")

    return pd.DataFrame(
        {"ein_norm": list(agg.keys()), "revocation_effective": list(agg.values())}
    )


def apply_revocation_filter(
    panel: pd.DataFrame,
    rev: pd.DataFrame,
) -> tuple[pd.DataFrame, int]:
    """
    Drop panel rows where the organization appears on the auto-revocation list and
    the (approximate) fiscal year ended on or after the revocation effective date.
    If revocation date is missing for that EIN, drop all rows for that EIN.
    """
    work = panel.copy()
    work["_ein_norm"] = work["EIN"].map(normalize_ein)
    work["_fy_end"] = work["FiscalYear"].map(fiscal_year_end)

    merged = work.merge(
        rev.rename(columns={"ein_norm": "_rev_ein"}),
        how="left",
        left_on="_ein_norm",
        right_on="_rev_ein",
    )
    on_list = merged["_rev_ein"].notna()
    known_date = merged["revocation_effective"].notna()

    unknown_on_list = on_list & ~known_date
    dated_drop = (
        on_list
        & known_date
        & (
            merged["_fy_end"].isna()
            | (merged["revocation_effective"] <= merged["_fy_end"])
        )
    )
    drop_mask = unknown_on_list | dated_drop
    removed = int(drop_mask.sum())
    kept = merged.loc[~drop_mask].drop(
        columns=["_ein_norm", "_fy_end", "_rev_ein", "revocation_effective"],
        errors="ignore",
    )
    return kept, removed


def main() -> int:
    root = project_root()
    raw_dir = root / "data" / "raw"
    out_path = root / OUTPUT_REL
    out_path.parent.mkdir(parents=True, exist_ok=True)
    cache_zip = raw_dir / REVOCATION_CACHE_NAME

    print("=== Build cleaned panel ===\n")

    # --- Load yearly files ---
    paths = discover_yearly_csvs(raw_dir)
    print(f"Found {len(paths)} yearly CSV(s):")
    for p in paths:
        print(f"  - {p.name}")

    frames: list[pd.DataFrame] = []
    for p in paths:
        df = pd.read_csv(p, low_memory=False)
        df["_source_file"] = p.name
        frames.append(df)

    stacked = pd.concat(frames, ignore_index=True)
    n_after_stack = len(stacked)
    print("\n--- Step 1: stack yearly files ---")
    print(f"  Rows: {n_after_stack:,}")

    # --- Require EIN + FiscalYear ---
    ein_ok = stacked["EIN"].map(lambda x: len(normalize_ein(x)) == 9)
    fy_ok = pd.to_numeric(stacked["FiscalYear"], errors="coerce").notna()
    keep_basic = ein_ok & fy_ok
    dropped_bad_keys = int((~keep_basic).sum())
    panel = stacked.loc[keep_basic].copy()
    n_after_keys = len(panel)
    print("\n--- Step 2: drop rows with missing/invalid EIN or FiscalYear ---")
    print(f"  Rows before: {n_after_stack:,}")
    print(f"  Rows after:  {n_after_keys:,}  (removed {dropped_bad_keys:,})")

    # --- Revocation ---
    print("\n--- Step 3: IRS auto-revocation (TEOS bulk list) ---")
    if not cache_zip.is_file():
        print("  Downloading revocation ZIP (cached for reruns)...")
        try:
            download_revocation_zip(cache_zip)
        except Exception as e:
            print(f"  ERROR: {e}", file=sys.stderr)
            return 1
    else:
        print(f"  Using cached revocation ZIP: {cache_zip.name}")

    try:
        rev_df = load_revocation_ein_dates(cache_zip)
    except Exception as e:
        print(f"  ERROR reading revocation file: {e}", file=sys.stderr)
        return 1

    print(f"  Distinct revoked EINs in file: {len(rev_df):,}")
    panel_before_rev = len(panel)
    panel, removed_rev = apply_revocation_filter(panel, rev_df)
    n_after_rev = len(panel)
    print(f"  Rows before filter: {panel_before_rev:,}")
    print(f"  Rows after filter:  {n_after_rev:,}  (removed {removed_rev:,})")

    # --- Numeric imputation (not NetAssets; not TotalEmployees) ---
    print("\n--- Step 4: numeric imputation (0 for selected flow fields) ---")
    impute_report: list[tuple[str, int]] = []
    for col in ZERO_FILL_NUMERIC_COLS:
        if col not in panel.columns:
            print(f"  SKIP missing column: {col}")
            continue
        s = pd.to_numeric(panel[col], errors="coerce")
        na_ct = int(s.isna().sum())
        panel[col] = s.fillna(0)
        impute_report.append((col, na_ct))
        print(f"  {col}: filled {na_ct:,} NA -> 0")
    print("  NetAssets: not imputed (stock; NA kept)")
    print("  TotalEmployees: not imputed (missing does not mean zero headcount)")

    # --- Final tidy ---
    panel = panel.drop(columns=["_source_file"], errors="ignore")
    sort_cols = [c for c in ("EIN", "FiscalYear") if c in panel.columns]
    if sort_cols:
        panel = panel.sort_values(sort_cols, kind="mergesort").reset_index(drop=True)

    panel.to_csv(out_path, index=False)
    print(f"\n--- Output ---")
    print(f"  Wrote {len(panel):,} rows -> {out_path}")

    print("\n=== Summary (data quality) ===")
    print(f"  Stack:                    {n_after_stack:,} rows")
    print(f"  After EIN/FY validity:    {n_after_keys:,} rows  (-{dropped_bad_keys:,})")
    print(f"  After revocation filter:  {n_after_rev:,} rows  (-{removed_rev:,})")
    print(f"  Final (same row count):   {len(panel):,} rows")
    print("  Imputation did not change row counts.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
