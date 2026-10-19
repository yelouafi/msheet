"""Independent, bounded practical-workflow inputs; requires openpyxl 3.1.5.

No msheet writer is used. Regenerate from this directory or the repository root.
"""
from pathlib import Path
from datetime import datetime, timedelta
import csv
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

ROOT = Path(__file__).resolve().parent
oracle = {}


def sheet(w, name, headers):
    s = w.create_sheet(name)
    s.append(headers)
    return s


def save(w, name):
    for s in w:
        s.freeze_panes = 'A2'
        for c in s[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill('solid', fgColor='DDEEFF')
        for col in 'ABCDEFGHIJKLMN':
            s.column_dimensions[col].width = 17
    w.save(ROOT / name)
    populated = sum(c.value is not None for s in w for row in s for c in row)
    formulas = sum(c.data_type == 'f' for s in w for row in s for c in row)
    assert populated <= 20000 and formulas <= 5000
    oracle[name] = {'populated': populated, 'formulas': formulas,
                    'sheets': {s.title: [s.max_row, s.max_column] for s in w}}


w = Workbook(); w.remove(w.active)
s = sheet(w, 'Budget', ['ID', 'Month', 'Category', 'Merchant', 'Amount', 'Account', 'Note'])
budget = []
for i in range(60):
    row = [f'TX{i+1:04}', ['Jan','Feb','Mar'][i % 3],
           ['Food','Travel','Office','Utilities'][i % 4], f'Merchant {i%13+1}',
           round((1250 + i*73) / 100 * (-1 if i in [11,37] else 1), 2),
           ['Card','Bank'][i % 2], 'Refund' if i in [11,37] else 'Purchase']
    budget.append(row); s.append(row)
for col, value in enumerate(['Category','Jan','Feb','Mar','Budget','Remaining','Share'],9): s.cell(1,col,value)
for r, cat in enumerate(['Food','Travel','Office','Utilities'],2):
    s.cell(r,9,cat)
    for col, mon in enumerate(['Jan','Feb','Mar'],10):
        s.cell(r,col,f'=SUMIFS($E$2:$E$62,$C$2:$C$62,$I{r},$B$2:$B$62,{chr(64+col)}$1)')
    s.cell(r,13,700); s.cell(r,14,f'=M{r}-SUM(J{r}:L{r})'); s.cell(r,15,f'=SUM(J{r}:L{r})/SUM($E$2:$E$62)')
s['I8']='Total'; s['J8']='=SUM(E2:E62)'; s.auto_filter.ref='A1:G61'
oracle['budget'] = {'total':round(sum(r[4] for r in budget),2), 'foodJan':round(sum(r[4] for r in budget if r[1]=='Jan' and r[2]=='Food'),2)}
s = sheet(w,'Rates',['Description','Rate','Effective','Owner','Note']); s.append(['Tax',0.2,'2026-10-01','Finance','Standard'])
s = sheet(w,'Orders',['ID','Product','Qty','Price','Discount','Net','Tax','Total','Destination','Record'])
orders=[]
for i in range(60):
    r=i+2; qty=i%7+1; price=round(8.5+i%11*1.25,2); disc=[0,.05,.1][i%3]
    s.append([f'INV{i+1:04}',f'P{i%60+1:03}',qty,price,disc,
              f'=LET(g,C{r}*D{r},g*(1-E{r}))',f'=F{r}*Rates!$B$2',f'=F{r}+G{r}',
              f'http://127.0.0.1:9/invoice/{i+1}',f'=LET(link,HYPERLINK(I{r},"Invoice"),link)'])
    orders.append(qty*price*(1-disc)*1.2)
s['L1']='Invoice total';s['L2']='=SUM(H2:H62)';s.auto_filter.ref='A1:J61'
for row in s.iter_rows(min_row=2,max_row=61,min_col=4,max_col=8):
    for c in row:c.number_format='#,##0.00'
oracle['orders']={'total':round(sum(orders),6),'first':orders[0]}
s=sheet(w,'Catalogue',['SKU','Description','Price','Opening','Supplier'])
for i in range(60): s.append([f'P{i+1:03}',f'Product {i+1}',round(4.25+i*.75,2),100+i*3,f'Supplier {i%7+1}'])
s=sheet(w,'Movements',['Order','SKU','Qty','Description','Price','Value','Stock'])
for i in range(80):
    r=i+2;sku=f'P{i%60+1:03}' if i!=79 else 'MISSING'
    s.append([f'MV{i+1:04}',sku,i%5+1,
              f'=XLOOKUP(B{r},Catalogue!$A$2:$A$62,Catalogue!$B$2:$B$62,"Missing")',
              f'=XLOOKUP(B{r},Catalogue!$A$2:$A$62,Catalogue!$C$2:$C$62,0)',f'=C{r}*E{r}',
              f'=IFERROR(VLOOKUP(B{r},Catalogue!$A$2:$D$62,4,FALSE)-SUMIF($B$2:$B$81,B{r},$C$2:$C$81),"Missing")'])
save(w,'operations.xlsx')

w=Workbook();w.remove(w.active)
s=sheet(w,'Projects',['Task','Owner','Status','Due','Progress','Estimate','Client'])
for i in range(60):s.append([f'Task {i+1:03}',['Amal','Ben','Chloé'][i%3],['Open','Doing','Done'][i%3],datetime(2026,10,1)+timedelta(days=i),[0,.5,1][i%3],i%8+2,f'Client {i%5+1}'])
s['I1']='Done';s['I2']='=COUNTIF(C2:C61,"Done")';s['J1']='Average progress';s['J2']='=AVERAGE(E2:E61)';s.auto_filter.ref='A1:G61'
dv=DataValidation(type='list',formula1='"Open,Doing,Done"');s.add_data_validation(dv);dv.add('C2:C61')
s.conditional_formatting.add('E2:E61',CellIsRule(operator='equal',formula=['1'],fill=PatternFill('solid',fgColor='CCFFCC')))
s=sheet(w,'Timesheets',['Date','Owner','Start','End','Hours','Rate','Pay','Week'])
for i in range(60):
    r=i+2; day=datetime(2026,10,28)+timedelta(days=i//3);start=22/24 if i==0 else 9/24;end=6/24 if i==0 else (16+i%3*.5)/24
    s.append([day,['Amal','Ben','Chloé'][i%3],start,end,f'=MOD(D{r}-C{r},1)*24',25+i%4*5,f'=E{r}*F{r}',f'=WEEKNUM(A{r},2)'])
    s.cell(r,1).number_format='yyyy-mm-dd'
    for c in [3,4]:s.cell(r,c).number_format='hh:mm'
    s.cell(r,7).number_format='$#,##0.00'
s['J1']='Hours';s['J2']='=SUM(E2:E61)';s['K1']='Week 44';s['K2']='=SUMIF(H2:H61,44,E2:E61)'
oracle['timesheets']={'hours':sum(8 if i==0 else 7+i%3*.5 for i in range(60))}
s=sheet(w,'Cleanup',['ID','Name','Email','Amount text','Mixed date','Clean name','Numeric amount','Clean email'])
for i in range(60):
    r=i+2;s.append([f'C{i%50:03}',f'  {"mARY" if i%2 else "ALI"}   Person {i%50}  ',f' USER{i%50}@Example.COM ',str(12.5+i*.25),['03/04/2026','2026-04-03','not a date'][i%3],f'=PROPER(TRIM(B{r}))',f'=VALUE(D{r})',f'=LOWER(TRIM(C{r}))'])
s=sheet(w,'Bank',['ID','Date','Description','Amount','Account'])
amounts=[]
for i in range(60):
    amount=round((2300+i*47)/100*(-1 if i%11==0 else 1),2);amounts.append(amount)
    s.append([f'R{i+1:04}',datetime(2026,10,1)+timedelta(days=i%28),f'Charge {i+1}',amount,'Checking'])
s=sheet(w,'Ledger',['ID','Date','Description','Amount','Account','Matches','Bank amount','Difference'])
for i in range(60):
    r=i+2;ident=f'R{i+1:04}' if i!=58 else 'R0001';amount=amounts[i]+(2.5 if i==4 else 0)
    s.append([ident,datetime(2026,10,1)+timedelta(days=i%28),f'Charge {i+1}',amount,'Checking',f'=COUNTIF(Bank!$A$2:$A$61,A{r})',f'=SUMIF(Bank!$A$2:$A$61,A{r},Bank!$D$2:$D$61)',f'=D{r}-G{r}'])
s['J1']='Ledger';s['J2']='=SUM(D2:D61)';s['K1']='Bank';s['K2']='=SUM(Bank!D2:D61)';s['L1']='Difference';s['L2']='=J2-K2';s['M1']='Duplicates';s['M2']='=COUNTIF(A2:A61,"R0001")';s.auto_filter.ref='A1:H61'
oracle['reconciliation']={'bank':round(sum(amounts),2),'ledger':round(sum(amounts)+2.5,2),'duplicateDifference':round(amounts[58]-amounts[0],2)}
save(w,'people.xlsx')

w=Workbook();w.remove(w.active)
s=sheet(w,'Sales',['ID','Region','Product','Qty','Price','Revenue','Status','Month'])
sales=[]
for i in range(120):
    r=i+2;row=[f'S{i+1:04}',['North','South','East','West'][i%4],['Tea','Coffee','Cocoa'][i%3],i%9+1,round(3.5+i%13*.65,2)]
    sales.append(row);s.append(row+[f'=D{r}*E{r}',['Paid','Pending'][i%2],['Oct','Nov','Dec'][i%3]])
s.auto_filter.ref='A1:H121';s['J1']='Visible revenue';s['J2']='=SUBTOTAL(109,F2:F122)'
s=sheet(w,'Report',['Region','Revenue','Control','Value','Notes'])
for r,region in enumerate(['North','South','East','West'],2):s.cell(r,1,region);s.cell(r,2,f'=SUMIF(Sales!B2:B122,A{r},Sales!F2:F122)')
s['C2']='Region';s['D2']='North';s['C3']='Branch';s['D3']=True
s['A9']='=SORT(UNIQUE(Sales!B2:B121))'
s['A16']='=FILTER(Sales!A2:F121,Sales!B2:B121=D2,"No matches")'
s['H1']='Branch total';s['H2']='=IF(D3,SUM(Sales!F2:F121),SUM(Sales!D2:D121))';s['H3']='=H2*2'
s['H5']='=LET(x,SUM(Sales!F2:F121),x/COUNTA(Sales!A2:A121))'
oracle['sales']={'total':round(sum(r[3]*r[4] for r in sales),6),'quantity':sum(r[3] for r in sales), 'regions':{k:round(sum(r[3]*r[4] for r in sales if r[1]==k),6) for k in ['North','South','East','West']}}
save(w,'analysis.xlsx')
w['Sales']['J161']='Spare rows for continued assessment after the boundary-loss reproduction'
save(w,'analysis-padded.xlsx')

for extension,delimiter in [('csv',','),('tsv','\t')]:
    with (ROOT/f'contacts.{extension}').open('w',newline='',encoding='utf-8') as f:
        writer=csv.writer(f,delimiter=delimiter);writer.writerow(['ID','Phone','Long ID','Literal','Name','Notes','Date','Amount','Active','Group'])
        for i in range(60):writer.writerow([f'{i+1:05}',f'+44123456{i:04}',f'123456789012345{i:02}', '=HYPERLINK("http://127.0.0.1:9/literal","Invoice")' if i==0 else ['=1+1','TRUE','1E10'][i%3],f'Chloé 東京 {i+1}','one\ntwo' if i%7==0 else 'München, team',['03/04/2026','2026-04-03'][i%2],12.5+i*.25,'TRUE',['A','B'][i%2]])
(ROOT/'oracle.json').write_text(json.dumps(oracle,indent=2)+'\n')
print(json.dumps(oracle,indent=2))
