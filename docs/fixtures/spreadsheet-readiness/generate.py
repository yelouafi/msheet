from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from datetime import datetime
from pathlib import Path
p=Path(__file__).resolve().parent
p.mkdir(parents=True,exist_ok=True)
w=Workbook();s=w.active;s.title='Sales'
s.append(['Order','Region','Qty','Price','Net','Tax','Total','Date'])
for r, row in enumerate([['00123','North',2,12.5],['00456','South',3,10],['00789','North',1,7.5],['00100','West',4,5]],2):
 s.append(row+[f'=C{r}*D{r}',f'=E{r}*Rates!$B$1',f'=E{r}+F{r}',datetime(2026,10,r)])
 for c in [4,5,6,7]:s.cell(r,c).number_format='#,##0.00'
 s.cell(r,8).number_format='yyyy-mm-dd'
s['J1']='North net';s['J2']='=SUMIF(B2:B5,"North",E2:E5)';s['K1']='Lookup';s['K2']='=VLOOKUP("00456",A2:G5,7,FALSE)';s['L1']='Visible net';s['L2']='=SUBTOTAL(109,E2:E5)'
s.auto_filter.ref='A1:H5'
for c in s[1]:c.font=Font(bold=True);c.fill=PatternFill('solid',fgColor='DDEEFF')
w.create_sheet('Rates')['B1']=0.2
w.save(p/'sales.xlsx')
w=Workbook();s=w.active;s.title='Types'
s.append(['ID','Literal','Percent','Date','Multiline','Unicode'])
for r,(id,t) in enumerate([('00123','=1+1'),('00000','TRUE'),('12345678901234567','2026-10-19'),('00456','1E10')],2):
 s.append([id,t,0.125,datetime(2026,10,19),'one\ntwo','München, 東京'])
 s.cell(r,2).data_type='s';s.cell(r,3).number_format='0.0%';s.cell(r,4).number_format='yyyy-mm-dd'
w.save(p/'types.xlsx')
(p/'contacts.csv').write_text('ID,Phone,Label,Notes\n00123,+441234567890,=1+1,"one\ntwo"\n00456,0123456789,TRUE,"München, 東京"\n',encoding='utf-8')
w=Workbook();s=w.active;s.title='Functions';s.append(['Function','Result'])
for name,f in [('SUM','=SUM(1,2,3)'),('SUMIFS','=SUMIFS(D2:D4,C2:C4,"A")'),('XLOOKUP','=XLOOKUP("B",C2:C4,D2:D4)'),('LET','=LET(x,2,x*3)'),('HYPERLINK','=HYPERLINK("https://example.com","Invoice")'),('LET sequential','=LET(x,2,y,x+3,x*y)'),('LET nested','=LET(x,2,LET(x,x+1,x)+x)'),('LET array','=LET(values,{1,2},values+values)'),('HYPERLINK omitted', '=HYPERLINK("https://example.com")'),('HYPERLINK numeric', '=HYPERLINK("https://example.com",12)'),('HYPERLINK IF/LET', '=IF(TRUE,LET(x,HYPERLINK("https://example.com","Same"),x),"Same")'),('HYPERLINK internal', '=HYPERLINK("#B5","LET control")')]:s.append([name,f])
for r,(a,n) in enumerate([('A',10),('B',20),('A',30)],2):s.cell(r,3,a);s.cell(r,4,n)
w.save(p/'functions.xlsx')
print('created three workbooks (<= 13 rows, 12 columns) and one CSV')
