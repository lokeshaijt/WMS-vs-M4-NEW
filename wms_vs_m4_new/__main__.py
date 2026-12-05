"""Command line:
python -m wms_vs_m4_new [template=prev.xlsx] m4=Stock_Report.xlsx wms=WMS_Stock.xlsx [dispatch=Dispatch.xlsx]
                        [transfer=Transaction_Report.xlsx] date=dd-mm-yyyy out=WMS_VS_M4_NEW.xlsx
"""
import datetime
import sys

from wms_vs_m4_new.builder import build

a = dict(x.split('=', 1) for x in sys.argv[1:])
d = datetime.datetime.strptime(a['date'], '%d-%m-%Y').date()
res = build(a.get('template'), a['m4'], a['wms'], a.get('out', f"WMS_VS_M4_NEW_{d:%d-%m-%Y}.xlsx"), d,
            a.get('dispatch'), a.get('transfer'))
for k, v in res.items():
    print(f'{k}: {v}')
