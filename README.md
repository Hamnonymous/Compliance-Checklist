# IT Risk & Compliance Checklist Tool

A lightweight tool that maps organizational security controls to **ISO 27001** and **NIST CSF 2.0** requirements, and automatically generates an **Excel compliance scoring dashboard**.

## What it does

- Maintains a single **controls register** (CSV) — each control mapped to its ISO 27001 Annex A clause and NIST CSF 2.0 function/category, with implementation status, priority, and owner.
- A Python script (`compliance_checker.py`) reads the register and generates a formatted **Excel dashboard** (`.xlsx`) with:
  - Overall compliance score (live formula, recalculates if you edit the register)
  - Status breakdown (Implemented / Partial / Not Implemented) + pie chart
  - Score by control category
  - Score by NIST CSF function (Govern, Identify, Protect, Detect, Respond, Recover) + bar chart
  - Auto-generated list of high-priority gaps

## Why this approach

No database, no server, no dependencies beyond `pandas` and `openpyxl`. Edit the CSV (or the Excel "Controls Register" tab directly) and re-run the script — everything downstream recalculates.

## Quick start

```bash
pip install pandas openpyxl
python compliance_checker.py data/controls_mapping.csv output/compliance_dashboard.xlsx
```

Open `output/compliance_dashboard.xlsx` — the **Dashboard** tab has the scorecard, the **Controls Register** tab has the raw data.

## Updating your controls

Edit `data/controls_mapping.csv` (or open it in Excel/Google Sheets). Columns:

| Column | Description |
|---|---|
| `control_id` | Unique ID, e.g. `CTL-001` |
| `control_name` | Short control name |
| `category` | Internal grouping (Governance, Access Control, etc.) |
| `iso27001_clause` | Mapped ISO/IEC 27001:2022 Annex A clause |
| `nist_csf_function` | One of GOVERN / IDENTIFY / PROTECT / DETECT / RESPOND / RECOVER |
| `nist_csf_category` | NIST CSF 2.0 subcategory code |
| `status` | `Implemented`, `Partial`, or `Not Implemented` |
| `priority` | `High`, `Medium`, `Low` |
| `owner` | Responsible person/team |
| `notes` | Free text |

Re-run the script (or just re-run `recalc` in Excel) after editing to refresh the dashboard.

## Scoring logic

`Implemented = 1.0`, `Partial = 0.5`, `Not Implemented = 0.0`. Category and framework-function scores are the average of all controls mapped to them.

## Google Sheets

The output CSV/XLSX can be directly imported into Google Sheets (`File > Import`) if you prefer a shared, cloud-based dashboard instead of the Excel file — the same status-based scoring logic can be replicated there with `AVERAGEIF`/`COUNTIF` formulas.

## Tech stack

Python 3, `pandas`, `openpyxl`. No external services, no API keys, no database.

## Disclaimer

This is a lightweight self-assessment aid, not a certified compliance audit tool. It does not replace a formal ISO 27001 gap assessment or NIST CSF profile conducted by a qualified auditor.

## License

MIT
