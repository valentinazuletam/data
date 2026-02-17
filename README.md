# data

This repository includes a reusable **basic GL dump analysis** workflow for `je_samples.xlsx`.

## What it does
The script `scripts/analyze_gl_dump.py` reads the Excel workbook and generates:

- `outputs/summary.md` - quick human-readable summary.
- `outputs/summary.json` - detailed structured stats by sheet/column.
- `outputs/sheet_overview.csv` - sheet-level row/column counts.

Current stats include:
- Row counts and column counts per sheet.
- Non-blank, blank, and unique counts per column.
- Date ranges for date-like columns (`*Date*`, `*Period*`).
- Basic numeric descriptive statistics (`min`, `max`, `mean`, `median`, `sum`).

## Run locally
```bash
python scripts/analyze_gl_dump.py
```

## GitHub Actions
Workflow file: `.github/workflows/gl-analysis.yml`

You can run it by:
- pushing updates to `je_samples.xlsx` or the analysis script, or
- triggering **GL Dump Basic Analysis** manually via `workflow_dispatch`.

The workflow uploads the `outputs/` folder as an artifact (`gl-analysis-outputs`) so you can download and review results.
