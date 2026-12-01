"""Recognise which export an uploaded workbook is, so a file put in the wrong upload box gets a clear message."""
import openpyxl

LABELS = {
    'template': 'previous WMS_VS_M4_NEW report (template)',
    'm4': 'M4 Stock Report (lot-wise) or Stock Report Summary',
    'wms': 'WMS Stock Report',
    'dispatch': 'Warehouse Dispatch Based on Date report',
    'transfer': 'M4 Transaction Report (WMS TRANSFER)',
}


def identify(path):
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
    except Exception:
        return None
    try:
        if {'WMS VS M4', 'WMS DATA', 'M4 DATA', 'Sheet1'} <= set(wb.sheetnames):
            return 'template'
        rows = []
        for r in wb.worksheets[0].iter_rows(max_row=12, values_only=True):
            rows.append({str(v).strip().lower() for v in r if v not in (None, '')})
        flat = set().union(*rows) if rows else set()
        if {'transaction type', 'item id', 'qty'} <= flat:
            return 'transfer'
        if 'warehouse_name' in flat and ('item id' in flat or 'itemid' in flat):
            return 'm4'
        if rows and {'pallet_no', 'dispatch_date'} <= rows[0]:
            return 'dispatch'
        if rows and {'item_code', 'total_cfc'} <= rows[0]:
            return 'wms'
        return None
    finally:
        wb.close()


def check(expected, path):
    """-> None if the file matches the upload box, else a message for the user."""
    got = identify(path)
    if got == expected:
        return None
    if got is None:
        return f"doesn't look like a {LABELS[expected]} (headers/sheets not recognised)."
    return f"looks like a {LABELS[got]}, not a {LABELS[expected]}."
