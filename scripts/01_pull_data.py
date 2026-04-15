"""
Extract nonprofit panel columns from **local IRS 990 XML bulk ZIPs** in ``data/raw``.

This repository previously pulled harmonized NCCS Core CSVs from the web. The data
source is now **only what exists locally** under ``data/raw``:

  ``<YEAR>_990*.zip``  (IRS 990 e-file public XML bulk downloads)

This script reads those ZIPs, extracts a small set of normalized variables, and
writes one yearly CSV to ``data/raw`` for downstream scripts to consume.

Outputs (one per ZIP year):

  ``data/raw/irs990_panel_taxyear_<TaxYr>.csv``

Notes:
- ``FiscalYear`` in the output is taken from the XML ``TaxYr`` field (tax year),
  which can differ from the ZIP filename year (often filing year).
- IRS 990 XML does not provide NTEE in a stable way; ``NTEEcc`` is left blank.
  Downstream peer-group logic will use ``?`` for the NTEE major letter.
"""

from __future__ import annotations

import csv
import re
import sys
import zipfile
from pathlib import Path

import pandas as pd
import xml.etree.ElementTree as ET

ZIP_GLOB = "*_990*.zip"

OUTPUT_COLUMNS: tuple[str, ...] = (
    "EIN",
    "OrganizationName",
    "State",
    "NTEEcc",
    "FiscalYear",
    "TaxYear",
    "TotalRevenue",
    "TotalExpenses",
    "NetAssets",
    "TotalContributions",
    "GovernmentGrants",
    "ProgramRevenue",
    "TotalEmployees",
    "ProgramExpenses",
)


def project_root() -> Path:
    return Path(__file__).resolve().parent.parent


def raw_dir() -> Path:
    d = project_root() / "data" / "raw"
    d.mkdir(parents=True, exist_ok=True)
    return d


def normalize_ein(val: object) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    digits = re.sub(r"\D", "", str(val).strip())
    if not digits:
        return ""
    if len(digits) > 9:
        digits = digits[-9:]
    return digits.zfill(9)


def format_ein_display(ein_norm: str) -> str:
    if not ein_norm or len(ein_norm) != 9:
        return ein_norm or ""
    return f"{ein_norm[:2]}-{ein_norm[2:]}"


def _first_text(root: ET.Element, local_name: str) -> str | None:
    el = root.find(f".//{{*}}{local_name}")
    if el is None or el.text is None:
        return None
    txt = el.text.strip()
    return txt if txt != "" else None


def extract_one_return(xml_bytes: bytes) -> dict[str, object]:
    root = ET.fromstring(xml_bytes)

    ein_norm = normalize_ein(_first_text(root, "EIN"))
    ein_disp = format_ein_display(ein_norm) if ein_norm else ""

    taxyr = _first_text(root, "TaxYr")
    tax_year = int(taxyr) if taxyr and taxyr.isdigit() else None

    name = _first_text(root, "BusinessNameLine1Txt")
    state = _first_text(root, "StateAbbreviationCd")

    def num(tag: str) -> float | None:
        t = _first_text(root, tag)
        if t is None:
            return None
        try:
            return float(t)
        except ValueError:
            return None

    total_rev = num("CYTotalRevenueAmt") or num("TotalRevenueAmt")
    total_exp = num("CYTotalExpensesAmt") or num("TotalFunctionalExpensesAmt") or num("TotalExpensesAmt")
    net_assets = num("NetAssetsOrFundBalancesEOYAmt")

    contrib = num("CYContributionsGrantsAmt") or num("ContributionsAndGrantsAmt")
    gov_grants = num("GovernmentGrantsAmt") or num("CYGovernmentGrantsAmt")
    prog_rev = num("CYProgramServiceRevenueAmt") or num("ProgramServiceRevenueAmt")
    employees = num("TotalEmployeeCnt")

    prog_exp = num("TotalProgramServiceExpensesAmt") or num("ProgramServiceExpensesAmt")

    return {
        "EIN": ein_disp,
        "OrganizationName": name,
        "State": state,
        "NTEEcc": "",
        # Filled by caller based on ZIP naming (your local year set is 2019–2025).
        "FiscalYear": None,
        "TaxYear": tax_year,
        "TotalRevenue": total_rev,
        "TotalExpenses": total_exp,
        "NetAssets": net_assets,
        "TotalContributions": contrib,
        "GovernmentGrants": gov_grants,
        "ProgramRevenue": prog_rev,
        "TotalEmployees": employees,
        "ProgramExpenses": prog_exp,
    }


def _zip_year(zip_path: Path) -> int | None:
    m = re.match(r"^(?P<y>\d{4})_990", zip_path.name)
    if not m:
        return None
    try:
        return int(m.group("y"))
    except ValueError:
        return None


def process_zip(zip_path: Path, out_dir: Path) -> Path:
    print(f"\n=== ZIP: {zip_path.name} ===", flush=True)
    z_year = _zip_year(zip_path)
    if z_year is None:
        raise ValueError(f"Could not parse year from ZIP filename: {zip_path.name}")
    out_tmp = out_dir / (zip_path.stem + ".extracted.tmp.csv")

    n_in = 0
    n_ok = 0
    tax_year_counts: dict[int, int] = {}

    with zipfile.ZipFile(zip_path) as zf, out_tmp.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(OUTPUT_COLUMNS))
        w.writeheader()

        names = [n for n in zf.namelist() if n.lower().endswith(".xml")]
        for i, name in enumerate(names, start=1):
            n_in += 1
            try:
                xml_bytes = zf.read(name)
                row = extract_one_return(xml_bytes)
            except Exception:
                continue

            row["FiscalYear"] = z_year
            if not row["EIN"]:
                continue

            n_ok += 1
            w.writerow(row)

            if i % 5_000 == 0:
                print(f"  Parsed {i:,} XML files; kept {n_ok:,}.", flush=True)

    if n_ok == 0:
        raise RuntimeError(f"No valid returns extracted from {zip_path}")

    out_path = out_dir / f"irs990_panel_filingyear_{z_year}.csv"
    if out_path.exists():
        out_tmp.unlink(missing_ok=True)
        print(f"  SKIP: {out_path.name} already exists.", flush=True)
        return out_path
    out_tmp.replace(out_path)
    print(f"  Extracted {n_ok:,} / {n_in:,} XML returns -> {out_path.name}", flush=True)
    return out_path


def main() -> int:
    out_dir = raw_dir()
    zips = sorted(out_dir.glob(ZIP_GLOB))
    if not zips:
        print(f"No ZIPs matching {ZIP_GLOB!r} found in {out_dir}", file=sys.stderr)
        return 1

    print("IRS 990 local extraction")
    print(f"  Input ZIPs: {len(zips)}")
    for zp in zips:
        print(f"   - {zp.name}")

    failures = 0
    for zp in zips:
        try:
            process_zip(zp, out_dir)
        except Exception as e:
            failures += 1
            print(f"  FAILED {zp.name}: {e}", file=sys.stderr)

    if failures:
        print(f"\nCompleted with {failures} ZIP-level failure(s).", file=sys.stderr)
        return 1
    print("\nAll ZIPs extracted successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
