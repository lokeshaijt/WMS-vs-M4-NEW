"""Build the WMS VS M4 NEW workbook.

Sheets (taken from the uploaded previous WMS_VS_M4_NEW file, which is used as the template):
  WMS DATA, Sheet1 (julian code -> date, hidden), WMS PIVOT, WMS VS M4, Sheet2, M4 PIVOT, M4 DATA

Logic (matches the manually made report):
  M4 SYSTEM STOCK  = M4 stock in WH-FG-MDKCBE + WH-FG-MDKCBE2 (FG2 counted as FG)
                     - WMS TRANSFER qty from the M4 Transaction Report (shown in Sheet2)
  PHYSICAL / WMS   = WMS Stock Report pallets received before the generation date
                     + today's dispatched pallets (Warehouse Dispatch report)
  DIFFERENCE       = M4 - WMS
  PZ - SYSTEM      = M4 stock in WH-PZ1-MDKCBE (+ WH-PZ1-MDKCBE2)
  pdn entry qty    = IF((DIFFERENCE + PZ) < 0, DIFFERENCE + PZ, 0)
"""
import collections
import copy
import datetime
import os

import openpyxl
from openpyxl.utils import get_column_letter as L

FG_WH = ('WH-FG-MDKCBE', 'WH-FG-MDKCBE2')
PZ_WH = ('WH-PZ1-MDKCBE', 'WH-PZ1-MDKCBE2')
PZ_UOMS = {'CFC', 'BAG'}            # finished-goods units only (PZ also holds PM / loose stock)
PM_WORDS = {'ENV', 'CFC', 'CTN', 'TAG', 'TRAY', 'POUCH', 'LAMINATED', 'LABEL', 'STICKER', 'LINER', 'SLEEVE',
            'LEAFLET', 'INNER', 'POLY', 'BOPP', 'FILTER', 'DIVIDER', 'BLEND', 'BOX', 'SHRINK', 'TEAR', 'GUM'}
# WMS item codes booked under the wrong item -> (M4 item id, name)
WMS_ITEM_MAP = {603: (19190, 'INDUS 12/100 DC ENV TBGS(BLEND 786)')}
DEFAULT_TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'template', 'WMS_VS_M4_NEW_template.xlsx')
TEMPLATE_SHEETS = ('WMS DATA', 'Sheet1', 'WMS PIVOT', 'WMS VS M4', 'Sheet2', 'M4 PIVOT', 'M4 DATA')
LOT_HEADERS = ['Lot_Code', 'Item Id', 'Item_Name', 'Item_Type_Name', 'Item_Group_Name', 'Qty', 'UOM_Name', 'Rate', 'Amount',
               'Lot_No', 'Status', 'Is Approved', 'Location_Name', 'Warehouse_Name', 'Lot_Entry_Date', 'Stock In KGS']


def _num(v):
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).replace(',', '').strip())
    except (TypeError, ValueError):
        return 0


# ---------------------------------------------------------------- readers
def read_m4(path):
    """M4 lot-wise Stock Report or Stock Report Summary -> list of
    (item id, name, uom, qty, 'FG'/'PZ', lot row for M4 DATA)."""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    hdr = None
    kind = None
    out = []
    loc = wh = None
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            if r and 'Warehouse_Name' in r and ('Item Id' in r or 'ItemId' in r):
                hdr = {str(k).strip(): i for i, k in enumerate(r) if k}
                kind = 'lot' if 'Item Id' in hdr else 'summary'
            continue
        if kind == 'lot':
            iid = r[hdr['Item Id']]
            if not isinstance(iid, (int, float)) or r[hdr['Item_Type_Name']] != 'PRODUCT':
                continue
            w = str(r[hdr['Warehouse_Name']] or '').strip()
            nm = str(r[hdr['Item_Name']]).strip()
            uom = str(r[hdr['UOM_Name']] or '').strip()
            row = [r[hdr[h]] if h in hdr else None for h in LOT_HEADERS]
        else:
            if r[0]:
                loc = r[0]
            if r[hdr['Warehouse_Name']]:
                wh = str(r[hdr['Warehouse_Name']]).strip()
            iid = r[hdr['ItemId']]
            if not isinstance(iid, (int, float)):
                continue
            w = wh
            nm = str(r[hdr['Item_Name']]).strip()
            uom = str(r[hdr['UOM_Name']] or '').strip()
            if nm.split() and nm.split()[0].upper() in PM_WORDS:
                continue
            row = [None, int(iid), nm, 'PRODUCT', None, _num(r[hdr['Qty Total']]), uom, None, None, None,
                   'AVAILABLE', None, loc, w, None, None]
        if w in FG_WH:
            side = 'FG'
        elif w in PZ_WH and uom.upper() in PZ_UOMS:
            side = 'PZ'
        else:
            continue
        qty = _num(row[5])
        row[13] = 'WH-FG-MDKCBE' if side == 'FG' else 'WH-PZ1-MDKCBE'       # FG2 / PZ1-2 shown under the main warehouse
        out.append((int(iid), nm, uom, qty, side, row))
    if hdr is None:
        raise ValueError('M4 stock file: header row with Item Id / Warehouse_Name not found')
    return out


def read_wms(path, gen_date):
    """WMS Stock Report -> (pallet rows kept, pallets skipped because received on/after the generation date)."""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    keep, skipped = [], []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or not isinstance(r[0], (int, float)):
            continue
        rd = r[8] if len(r) > 8 else None
        if isinstance(rd, datetime.datetime) and rd.date() >= gen_date:
            skipped.append(r)
        else:
            row = list(r[:9]) + [None] * (9 - len(r[:9]))
            if int(row[0]) in WMS_ITEM_MAP:
                row[0], row[1] = WMS_ITEM_MAP[int(row[0])]
            keep.append(tuple(row))
    return keep, skipped


def read_dispatch(path):
    """Warehouse Dispatch report (pallet_no, dispatch_date, item_code, item_name, julian_code, CFC)
    -> rows in WMS Stock Report layout."""
    if not path:
        return []
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and len(r) > 5 and isinstance(r[2], (int, float)):
            iid, nm = WMS_ITEM_MAP.get(int(r[2]), (int(r[2]), r[3]))
            out.append((iid, nm, None, _num(r[5]), r[0], None, None, r[4], None))
    return out


def read_transfer(path, gen_date=None):
    """M4 Transaction Report (WMS TRANSFER) -> {item id: [name, total qty]} to subtract from M4 stock."""
    d = collections.OrderedDict()
    if not path:
        return d
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    hdr = None
    period = {}
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            if r and r[0] in ('From Date:', 'To Date:'):
                period[r[0]] = str(r[1]).strip()
            if r and 'Item Id' in r and 'Qty' in r and 'Transaction Type' in r:
                hdr = {str(k).strip(): i for i, k in enumerate(r) if k}
            continue
        if not r or not isinstance(r[hdr['Item Id']], (int, float)):
            continue
        if str(r[hdr['Transaction Type']] or '').strip().upper() != 'WMS TRANSFER':
            continue
        iid = int(r[hdr['Item Id']])
        p = d.setdefault(iid, [str(r[hdr['Item_Name']] or '').strip() if 'Item_Name' in hdr else '', 0])
        p[1] += _num(r[hdr['Qty']])
    if hdr is None:
        raise ValueError('Transaction Report: header row with Transaction Type / Item Id / Qty not found')
    if gen_date is not None and period:
        want = gen_date.strftime('%d-%m-%Y')
        if any(v != want for v in period.values()):
            raise ValueError(f"Transaction Report is for {period.get('From Date:')} to {period.get('To Date:')}, "
                             f"expected {want} (the generation date). Export it again for {want}.")
    return collections.OrderedDict(sorted(d.items()))


# ---------------------------------------------------------------- workbook helpers
def _clear(sh, first):
    for m in [m for m in sh.merged_cells.ranges if m.min_row >= first]:
        sh.unmerge_cells(str(m))
    if sh.max_row >= first:
        sh.delete_rows(first, sh.max_row - first + 1)


def _styles(sh, row, ncol):
    return [copy.copy(sh.cell(row, c)._style) for c in range(1, ncol + 1)]


def _write(sh, row, vals, styles):
    for c, v in enumerate(vals, 1):
        x = sh.cell(row, c, v)
        if c <= len(styles):
            x._style = copy.copy(styles[c - 1])


def _fill_julian(sh, gen_date):
    """Sheet1: julian code (YYDDD) -> date, used by WMS DATA 'DATE OF PDN'. Years 2024 .. next year."""
    if sh.max_row > 1:
        sh.delete_rows(1, sh.max_row)
    d = datetime.date(2024, 1, 1)
    end = datetime.date(gen_date.year + 1, 12, 31)
    r = 1
    while d <= end:
        sh.cell(r, 1, int(f'{d:%y}{d.timetuple().tm_yday:03d}'))
        c = sh.cell(r, 2, datetime.datetime(d.year, d.month, d.day))
        c.number_format = 'dd-mm-yyyy'
        d += datetime.timedelta(days=1)
        r += 1
    sh.sheet_state = 'hidden'


# ---------------------------------------------------------------- main
def build(template, m4, wms, out, gen_date, dispatch=None, transfer=None):  # template may be None
    """template: optional - a previous WMS_VS_M4_NEW .xlsx for formats (default: the blank template bundled with the code); m4: M4 lot-wise Stock Report (or Stock Report Summary);
    wms: WMS Stock Report; dispatch: today's Warehouse Dispatch report (optional);
    transfer: M4 Transaction Report (WMS TRANSFER) - its qty is subtracted from M4 stock via Sheet2 (optional);
    gen_date: datetime.date - WMS pallets received on/after this date are not counted."""
    if isinstance(gen_date, datetime.datetime):
        gen_date = gen_date.date()
    wb = openpyxl.load_workbook(template or DEFAULT_TEMPLATE)
    missing = [s for s in TEMPLATE_SHEETS if s not in wb.sheetnames]
    if missing:
        raise ValueError(f'template is missing sheet(s): {", ".join(missing)}')
    wb._external_links = []                                   # old links to other workbooks are not needed

    _fill_julian(wb['Sheet1'], gen_date)
    m4rows = read_m4(m4)
    wrows, skipped = read_wms(wms, gen_date)
    drows = read_dispatch(dispatch)
    s2 = read_transfer(transfer, gen_date)

    piv = collections.OrderedDict()
    for iid, nm, uom, q, side, _ in sorted(m4rows, key=lambda x: (x[0], x[4])):
        p = piv.setdefault(iid, {'name': nm, 'uom': uom, 'FG': 0, 'PZ': 0})
        p[side] += q
    wpiv = collections.OrderedDict()
    for r in sorted(wrows + drows, key=lambda x: x[0]):
        p = wpiv.setdefault(int(r[0]), [str(r[1] or '').strip(), 0])
        p[1] += _num(r[3])

    # ---- WMS DATA: pallets till yesterday + pallets dispatched today
    sh = wb['WMS DATA']
    st = _styles(sh, 2, 12)
    _clear(sh, 2)
    allw = wrows + drows
    for i, r in enumerate(allw, 2):
        _write(sh, i, list(r[:9]) + [f'=IF(H{i}="","",_xlfn.NUMBERVALUE(LEFT(H{i},5)))',
                                    f'=IF(J{i}="","",VLOOKUP(J{i},Sheet1!A:B,2,0))'], st)
    sh.auto_filter.ref = f'A1:K{len(allw) + 1}'

    # ---- WMS PIVOT (static table)
    sh = wb['WMS PIVOT']
    sh._pivots = []
    st = _styles(sh, 4, 4)
    _clear(sh, 4)
    for i, (iid, (nm, q)) in enumerate(wpiv.items(), 4):
        _write(sh, i, [iid, nm, q, f"=VLOOKUP(A{i},'WMS VS M4'!A:A,1,0)"], st)
    n = 4 + len(wpiv)
    sh.cell(n, 1, 'Grand Total')
    sh.cell(n, 3, f'=SUM(C4:C{n - 1})')
    sh.auto_filter.ref = f'A3:D{n}'

    # ---- Sheet2: WMS TRANSFER qty per item (Transaction Report), subtracted from M4 FG stock
    sh = wb['Sheet2']
    st = _styles(sh, 2, 3)
    _clear(sh, 2)
    for i, (iid, (nm, q)) in enumerate(s2.items(), 2):
        _write(sh, i, [iid, nm or (piv.get(iid) or {}).get('name') or (wpiv.get(iid) or [''])[0], q], st)
    n = 2 + len(s2)
    sh.cell(n, 1, 'Grand Total')
    sh.cell(n, 3, f'=SUM(C2:C{n - 1})' if s2 else 0)

    # ---- M4 PIVOT (static): FG | PZ1 | Grand Total | check
    sh = wb['M4 PIVOT']
    sh._pivots = []
    st = _styles(sh, 5, 8)
    _clear(sh, 5)
    for c, v in enumerate(['Item Id', 'Item_Name', 'UOM_Name', 'WH-FG-MDKCBE', 'WH-PZ1-MDKCBE', 'Grand Total', None, None], 1):
        sh.cell(4, c).value = v
    for i, (iid, p) in enumerate(piv.items(), 5):
        _write(sh, i, [iid, p['name'], p['uom'], p['FG'] or None, p['PZ'] or None, p['FG'] + p['PZ'], None,
                       f"=VLOOKUP(A{i},'WMS VS M4'!A:B,1,0)"], st)
    n = 5 + len(piv)
    sh.cell(n, 1, 'Grand Total')
    for c in (4, 5, 6):
        sh.cell(n, c, f'=SUM({L(c)}5:{L(c)}{n - 1})')
    sh.auto_filter.ref = f'F4:H{n}'

    # ---- M4 DATA
    sh = wb['M4 DATA']
    st = _styles(sh, 2, 16)
    _clear(sh, 2)
    for i, x in enumerate(m4rows, 2):
        _write(sh, i, x[5], st)
    sh.auto_filter.ref = f'A1:P{len(m4rows) + 1}'

    # ---- WMS VS M4
    sh = wb['WMS VS M4']
    st = _styles(sh, 3, 9)
    h3 = sh.row_dimensions[3].height
    cf = [(str(r.sqref), rule) for r in sh.conditional_formatting for rule in r.rules]
    items = {i for i, p in piv.items() if p['FG'] or p['uom'].upper() in PZ_UOMS} | set(wpiv)
    names = {i: (piv.get(i, {}).get('name') or wpiv[i][0]) for i in items}

    def diff(i):
        return piv.get(i, {}).get('FG', 0) - s2.get(i, [None, 0])[1] - wpiv.get(i, [None, 0])[1]

    order = sorted(items, key=lambda i: (diff(i), names[i]))
    _clear(sh, 3)
    for k, i in enumerate(order, 3):
        _write(sh, k, [i, names[i],
                       f"=IFERROR(VLOOKUP(A{k},'M4 PIVOT'!A:D,4,0),0)-IFERROR(VLOOKUP(A{k},Sheet2!A:C,3,0),0)",
                       f"=IFERROR(VLOOKUP(A{k},'WMS PIVOT'!A:C,3,0),0)", f'=C{k}-D{k}',
                       f"=IFERROR(VLOOKUP(A{k},'M4 PIVOT'!A:E,5,0),0)", f'=IF((E{k}+F{k})<0,(E{k}+F{k}),0)', None, None], st)
        sh.row_dimensions[k].height = h3
    last = 2 + len(order)
    sh.conditional_formatting = type(sh.conditional_formatting)()
    for sq, rule in cf:
        col = sq.split(':')[0].rstrip('0123456789')
        sh.conditional_formatting.add(f'{col}3:{col}{max(last, 3)}', rule)
    sh.auto_filter.ref = f'A2:I{max(last, 3)}'
    sh['C1'] = '=TODAY()'

    wb.active = wb.sheetnames.index('WMS VS M4')
    for s in wb:
        s.sheet_view.tabSelected = (s.title == 'WMS VS M4')
    wb.calculation.fullCalcOnLoad = True                     # Excel recalculates every formula on open
    wb.save(out)

    m4_fg = sum(p['FG'] for p in piv.values())
    wms_tot = sum(v[1] for v in wpiv.values())
    adj = sum(v[1] for v in s2.values())
    return {
        'items': len(order),
        'items with difference': sum(1 for i in items if diff(i) != 0),
        'M4 FG stock': round(m4_fg),
        'WMS TRANSFER qty subtracted (Sheet2)': round(adj),
        'WMS TRANSFER items': len(s2),
        'M4 SYSTEM STOCK': round(m4_fg - adj),
        'PHYSICAL / WMS STOCK': round(wms_tot),
        'DIFFERENCE': round(m4_fg - adj - wms_tot),
        'PZ - SYSTEM': round(sum(p['PZ'] for p in piv.values())),
        'WMS pallets counted': len(wrows),
        'WMS pallets received on/after generation date (excluded)': len(skipped),
        'dispatched pallets added to WMS': len(drows),
        'dispatched CFC added to WMS': round(sum(_num(r[3]) for r in drows)),
    }
