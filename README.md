# WMS VS M4 NEW generator

Streamlit app that builds the **WMS VS M4 NEW** workbook (WMS DATA, Sheet1, WMS PIVOT, WMS VS M4, Sheet2, M4 PIVOT, M4 DATA)
from the day's M4 and WMS exports.

## Uploads
| Box | File |
|---|---|
| Template | previous WMS_VS_M4_NEW .xlsx (formats + Sheet1 julian-code table) |
| M4 stock | M4 *Stock Report* (lot-wise) — or *Stock Report Summary* |
| WMS stock | WMS *Stock Report* (item_code, item_name, bin_no, total_cfc, pallet_no, …, receiving_date) |
| Dispatch (optional) | *Warehouse Dispatch Based on Date Report* for today |
| Sheet2 (optional) | adjustment list Item Id / Item_Name / Qty — upload a workbook with a Sheet2 or a csv, or type rows in the table |

## Logic
- **M4 SYSTEM STOCK** = M4 PRODUCT stock in WH-FG-MDKCBE + WH-FG-MDKCBE2 − Sheet2 qty
- **PHYSICAL / WMS STOCK** = WMS pallets received before the generation date + pallets dispatched today
- **DIFFERENCE** = M4 − WMS
- **PZ - SYSTEM** = M4 stock in WH-PZ1-MDKCBE (+ WH-PZ1-MDKCBE2), CFC/BAG units only
- **pdn entry qty** = IF((DIFFERENCE + PZ) < 0, DIFFERENCE + PZ, 0)
- Rows sorted by DIFFERENCE ascending. Formulas recalculate when the file is opened in Excel.

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

Command line:
```bash
python -m wms_vs_m4_new template=prev.xlsx m4=Stock_Report.xlsx wms=WMS_Stock.xlsx dispatch=Dispatch.xlsx date=01-12-2026 out=WMS_VS_M4_NEW_01-12-2026.xlsx
```

## Deploy on Streamlit Community Cloud
New app → this repository → branch `main` → main file `app.py`.

Company data files (.xlsx) are uploaded in the app and are never committed (see `.gitignore`).
