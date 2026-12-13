# Student Success Benchmarking: Ohio's Public Universities

Live page: https://aaquil10.github.io/portfolio/ir-dashboard/

An institutional research case study comparing retention, graduation and equity gaps across Ohio's 13 public universities, using IPEDS data from NCES.

## Reproduce
1. Download from the IPEDS Data Center (Complete Data Files): `HD2023`, `EF2018D`–`EF2024D`, `DRVGR2021`–`DRVGR2024` (2024 files are under nces.ed.gov/ipeds/complete-data-files/), and unzip them into `raw/`.
2. `python analysis/build_data.py raw data`: filters the peer set, builds tidy tables and runs the QA checks.
3. `python analysis/run_sql.py data analysis/queries.sql`: runs the SQL that backs each finding.
4. Open `analysis.ipynb` for the full step-by-step analysis.
5. `python analysis/export_json.py data` then `python analysis/inject.py analysis/template.html data/dashboard_data.json index.html`: rebuilds the page.

Tools: Python (pandas, NumPy), SQL (SQLite) and vanilla JavaScript/SVG charts.
