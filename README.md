# WMS VS M4 NEW generator

Streamlit app that builds the **WMS VS M4 NEW** workbook (WMS DATA, Sheet1, WMS PIVOT, WMS VS M4, Sheet2, M4 PIVOT, M4 DATA)
from the day's M4 and WMS exports.

## Uploads
| Box | File |
|---|---|
| M4 stock | M4 *Stock Report* (lot-wise) — or *Stock Report Summary* |
| WMS stock | WMS *Stock Report* (item_code, item_name, bin_no, total_cfc, pallet_no, …, receiving_date) |
| Dispatch (optional) | *Warehouse Dispatch Based on Date Report* for today |
| WMS transfer (optional) | M4 *Transaction Report*, Transaction Type **WMS TRANSFER** — Qty per item is listed in Sheet2 and subtracted from M4 |

The report layout comes from `wms_vs_m4_new/template/WMS_VS_M4_NEW_template.xlsx` (formats only, no data);
the Sheet1 julian-code → date table is generated.

## Logic
- **M4 SYSTEM STOCK** = M4 PRODUCT stock in WH-FG-MDKCBE + WH-FG-MDKCBE2 − WMS TRANSFER qty (Transaction Report, shown in Sheet2)
- **PHYSICAL / WMS STOCK** = WMS pallets received before the generation date + pallets dispatched today
- **DIFFERENCE** = M4 − WMS
- **PZ - SYSTEM** = M4 stock in WH-PZ1-MDKCBE (+ WH-PZ1-MDKCBE2), CFC/BAG units only
- **pdn entry qty** = IF((DIFFERENCE + PZ) < 0, DIFFERENCE + PZ, 0)
- WMS item 603 *INDUS 12/100 DC ENV TBGS* is booked as 19190 *INDUS 12/100 DC ENV TBGS(BLEND 786)* (`WMS_ITEM_MAP` in builder.py)
- Rows sorted by DIFFERENCE ascending. Formulas recalculate when the file is opened in Excel.

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

Command line:
```bash
python -m wms_vs_m4_new m4=Stock_Report.xlsx wms=WMS_Stock.xlsx dispatch=Dispatch.xlsx transfer=Transaction_Report.xlsx date=01-12-2026 out=WMS_VS_M4_NEW_01-12-2026.xlsx
```

## Deploy on Streamlit Community Cloud
New app → this repository → branch `main` → main file `app.py`.

Company data files (.xlsx) are uploaded in the app and are never committed (see `.gitignore`).
