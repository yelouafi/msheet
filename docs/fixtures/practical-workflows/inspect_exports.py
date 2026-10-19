"""Inspect actual browser downloads using independent ZIP/XML/CSV readers."""
from pathlib import Path
import csv
import gzip
import json
from openpyxl import load_workbook

root=Path(__file__).resolve().parents[3]/'.tmp/practical-workflows'
p=root/'13-lifecycle-downloads'
formula=load_workbook(p/'operations.xlsx',data_only=False)
values=load_workbook(p/'operations.xlsx',data_only=True)
assert formula.sheetnames==['Budget','Rates','Orders','Catalogue','Movements']
s=formula['Orders'];v=values['Orders']
assert s['A2'].data_type=='s' and s['A2'].value=='INV0001'
assert s['C2'].value==5 and v['H2'].value==51
assert s['F2'].value.text=='=_xlfn.LET(_xlpm.g,C2*D2,_xlpm.g*(1-E2))'
assert s['G2'].value.text=='=F2*Rates!$B$2'
assert s['J2'].value.text=='=_xlfn.LET(_xlpm.link,HYPERLINK(I2,"Invoice"),_xlpm.link)'
assert s['J2'].hyperlink is None  # Derived target must not freeze into an annotation.
assert s['D2'].number_format=='#,##0.00'
assert s.freeze_panes=='A2' and s.auto_filter.ref=='A1:J61'
rows=list(csv.reader((p/'Orders.csv').open(newline='',encoding='utf-8')))
assert len(rows)==61 and rows[1][:3]==['INV0001','P001','6']
assert rows[1][5:8]==['51.00','10.20','61.20'] and rows[1][9]=='Invoice'
native=json.loads(gzip.decompress((p/'operations.msheet').read_bytes()))
assert native['version']==5 and native['format']=='msheet'
g=root/'16-google-sheets-downloads/class-data.xlsx'
w=load_workbook(g,data_only=False);v=load_workbook(g,data_only=True)
assert w['Class Data']['A2'].value=='Alexandra updated'
assert w['Class Data']['H2'].value.text=='=COUNTIF(B2:B31,"Female")'
assert v['Class Data']['H2'].value==15
print('Independent inspection passed: native envelope, XLSX IDs/formulas/caches/styles/filter/freeze/link policy, 60-row CSV, and Sheets-origin export.')
