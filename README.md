# Nonprofit Resilience Intelligence Platform

A data analytics pipeline and interactive dashboard that turns seven years of IRS Form 990 filings into transparent, decision-ready insights about U.S. nonprofit financial health.

Built for **Aggie Hack 2026** — Fairlight Advisors challenge.

---

## What It Does

| Module | Output |
|--------|--------|
| `01_pull_data.py` | Extracts financials from local IRS 990 XML ZIPs → per-year CSVs |
| `build_cleaned_panel.py` | Stacks yearly CSVs, removes revoked orgs, imputes zeros |
| `engineer_features.py` | Engineers 7 features per org per year (runway, efficiency, diversity, growth…) |
| `compute_resilience_scores.py` | Composite resilience score + Green/Yellow/Red tier per org |
| `funding_shock_simulation.py` | Three funding shock scenarios (A: −30% grants, B: −50% contribs, C: both) |
| `identify_hidden_gems.py` | Identifies high-efficiency, low-revenue "hidden gem" nonprofits |
| `build_presentation.py` | Generates the 12-slide Aggie Hack PowerPoint from real data |

---

## Key Findings (134,165 organizations · 2019–2025)

- **73%** of nonprofits sit in the Yellow resilience tier — not failing, but fragile
- **31.5%** of Green/Yellow-scored orgs collapse to **Critical** under a combined funding shock
- **42,605** orgs would face under 3 months of runway if grants dropped 30% and contributions dropped 50% simultaneously
- **193 Hidden Gems** identified: high program efficiency, positive growth, lean budgets
- Median nonprofit revenue declined ~12% from 2019 to 2024

---

## Dashboard

An interactive 5-tab HTML dashboard served locally via Python:

| Tab | Contents |
|-----|----------|
| Overview | KPI strip · Tier & outcome donuts · US choropleth maps · Size band breakdown |
| Resilience | Score histogram · Radar by tier · Score vs runway scatter |
| Shock Simulation | Scenario A/B/C outcomes · Runway drop histogram · Stress scatter |
| Peer Benchmarking | Live ProPublica 990 enrichment · Percentile bars · Top performer table |
| Org Explorer | Full 134K org table with filters by state, tier, size, outcome |

### Running the Dashboard

```bash
# Option 1 — double-click
outputs/launch_dashboard.bat

# Option 2 — manual
cd outputs
python -m http.server 8000
# then open http://localhost:8000/dashboard.html
```

> **Note:** `dashboard_data.json` (25 MB) and `shock_simulation.csv` are not tracked by git (too large).  
> Run `python scripts/build_dashboard_data.py` after setting up your data to regenerate them.

---

## Setup

```bash
# 1. Create virtual environment
python -m venv venv
venv\Scripts\activate        # Windows
# source venv/bin/activate   # Mac/Linux

# 2. Install dependencies
pip install -r requirements.txt

# 3. Place IRS 990 ZIP files in data/raw/
#    Naming convention: 2022_990.zip, 2023_990.zip, etc.

# 4. Run the pipeline in order
python scripts/01_pull_data.py
python scripts/build_cleaned_panel.py
python scripts/engineer_features.py
python scripts/compute_resilience_scores.py
python scripts/funding_shock_simulation.py
python scripts/identify_hidden_gems.py
```

---

## Project Structure

```
nonprofit-resilience/
├── data/
│   ├── raw/          # IRS 990 ZIPs (not tracked — too large) + extracted CSVs
│   └── processed/    # cleaned_panel.csv, features.csv, resilience_scores.csv
├── outputs/
│   ├── dashboard.html          ✓ tracked
│   ├── dashboard_data.json     ✗ not tracked (25 MB — regenerate locally)
│   ├── hidden_gems.csv         ✓ tracked
│   ├── shock_simulation.csv    ✗ not tracked (17 MB — regenerate locally)
│   └── aggie_hack_2026_nonprofit_resilience.pptx  ✓ tracked
├── scripts/          # All Python pipeline scripts
├── requirements.txt
└── README.md
```

---

## Data Source

- **IRS Form 990** filings (public domain) — downloaded from IRS bulk data
- **IRS TEOS Revocation List** — used to remove automatically revoked organizations
- **ProPublica Nonprofit Explorer API** — live enrichment in the dashboard (no API key required)

---

## Tech Stack

`Python` · `pandas` · `numpy` · `xml.etree` · `python-pptx` · `Chart.js` · `D3.js` · `TopoJSON` · `ProPublica API`
