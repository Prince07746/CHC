# The Holy Supper – International Church CRM

Brief: `Script e indicazioni database.docx`.

## Where things are
| Path | What |
|---|---|
| `output/The Holy Supper – International Church CRM.xlsx` | The CRM (8 sheets). Open this. |
| `output/versions/` | Timestamped copy saved on every rebuild. |
| `data/research/*.json` | Raw research batches, one per research block (format: `data/RESEARCH_SCHEMA.md`). |
| `data/id_registry.json` | Permanent IDs (IT-CH-000001, NW-000001…). Don't delete. |
| `data/exclusions_log.csv` | Organisations excluded and why (kept out of the CRM). |
| `data/source_log.csv` | Sources consulted per batch (kept out of the CRM, as the brief requires). |
| `scripts/build_crm.py` | Rebuilds the workbook from all batches. |
| `scripts/verify_crm.ps1` | Opens the file in Excel, recalculates, reports formula errors and KPIs. |

## Rebuild
```powershell
python scripts\build_crm.py
powershell -ExecutionPolicy Bypass -File scripts\verify_crm.ps1
```

## What you can edit in Excel (kept on rebuild)
- Any non-formula cell in **Church Database**, **Church Networks**, **Distributors** (your value wins over research data).
- **Global Assumptions** on the Dashboard (blue on gold).
- The whole **Sales Pipeline** (type a Lead ID, the rest fills in).

Formula columns (black text, e.g. Lead Score, Lead Priority, demand) are recalculated. Rows you delete in Excel come back on rebuild — to drop a record, set its Contact Status to "Not Interested" or tell Claude to exclude it.
