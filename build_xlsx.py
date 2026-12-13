import csv, json, math
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.properties import PageSetupProperties

D = 'data/'
OUT = 'Self_Cleaning_Monthly_Report.xlsx'
raw = json.load(open(D + 'raw_export.json'))
rdc = lambda n: list(csv.DictReader(open(D + n)))
L_BR, L_CU, L_PR, L_PAY = rdc('lookup_branch.csv'), rdc('lookup_customer.csv'), rdc('lookup_product.csv'), rdc('lookup_payment.csv')
STD_BR = list(dict.fromkeys(r['Standard'] for r in L_BR))
STD_CU = list(dict.fromkeys(r['Standard'] for r in L_CU))
STD_PR = list(dict.fromkeys((r['Standard'], r['Category']) for r in L_PR))
STD_PAY = list(dict.fromkeys(r['Standard'] for r in L_PAY))
CATS = list(dict.fromkeys(c for _, c in STD_PR))
LAST = 3001                                   # formulas run to this row: room for 3,000 exported lines

F = lambda **k: Font(name='Arial', **k)
INK, MUTED, BLUE, ORANGE, RED, GREY, NAVY, GREEN = '1A1A1A', '666666', '2A78D6', 'EB6834', 'B42318', '9AA5B1', '14264A', '2E7D32'
fill = lambda c: PatternFill('solid', fgColor=c)
thin = Side(style='thin', color='D9D9D9'); under = Border(bottom=thin)
NUM, PCT, GROW, DATE = '#,##0', '0.0%', '+0.0%;-0.0%;0.0%', 'dd/mm/yyyy'

wb = Workbook()
rp = wb.active; rp.title = 'Report'
ck = wb.create_sheet('Checks'); cl = wb.create_sheet('Clean'); rw = wb.create_sheet('Raw_export')
lk = wb.create_sheet('Lookups'); ls = wb.create_sheet('Lists'); ca = wb.create_sheet('Calc'); ab = wb.create_sheet('About')

def name(n, ref): wb.defined_names[n] = DefinedName(n, attr_text=ref)

# ---------- Raw_export ----------
raw_head = ['Date', 'Invoice', 'Branch', 'Customer', 'Product', 'Qty', 'Amount', 'Payment']
rw.append(raw_head)
for r in raw:
    row = []
    for i, v in enumerate(r):
        if isinstance(v, list): v = date.fromisoformat(v[1])
        row.append(v)
    rw.append(row)
for row in rw.iter_rows(min_row=1):
    for c in row:
        c.font = F(size=10, bold=c.row == 1, color='FFFFFF' if c.row == 1 else INK)
        if c.row == 1: c.fill = fill('5B6572'); c.alignment = Alignment(horizontal='center')
        elif c.column == 1 and isinstance(c.value, date): c.number_format = DATE
for L, w in zip('ABCDEFGH', (13, 12, 18, 30, 28, 9, 14, 16)): rw.column_dimensions[L].width = w
rw.freeze_panes = 'A2'
rw['J1'] = 'Paste the new export over columns A to H, from row 2 down (up to 3,000 lines). Clear the old rows first. Do not change the header row.'
rw['J1'].font = F(size=10, bold=True, color=RED)

# ---------- Lookups ----------
def lookup_block(ws, col, title, heads, rows):
    for j, h in enumerate(heads):
        c = ws.cell(1, col + j, h); c.font = F(size=10, bold=True, color='FFFFFF'); c.fill = fill(NAVY)
        ws.column_dimensions[c.column_letter].width = 26 if j == 0 else 18
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r): ws.cell(i, col + j, v).font = F(size=10)
lookup_block(lk, 1, 'Branch', ['Branch as exported', 'Branch (standard)'], [(r['AsExported'], r['Standard']) for r in L_BR])
lookup_block(lk, 4, 'Customer', ['Customer as exported', 'Customer (standard)'], [(r['AsExported'], r['Standard']) for r in L_CU])
lookup_block(lk, 7, 'Product', ['Product as exported', 'Product (standard)', 'Category'], [(r['AsExported'], r['Standard'], r['Category']) for r in L_PR])
lookup_block(lk, 11, 'Payment', ['Payment as exported', 'Payment (standard)'], [(r['AsExported'], r['Standard']) for r in L_PAY])
lk.freeze_panes = 'A2'
LKN = 300
for n, ref in (('BrKey', f'Lookups!$A$2:$A${LKN}'), ('BrStd', f'Lookups!$B$2:$B${LKN}'), ('CuKey', f'Lookups!$D$2:$D${LKN}'), ('CuStd', f'Lookups!$E$2:$E${LKN}'),
               ('PrKey', f'Lookups!$G$2:$G${LKN}'), ('PrStd', f'Lookups!$H$2:$H${LKN}'), ('PrCat', f'Lookups!$I$2:$I${LKN}'),
               ('PayKey', f'Lookups!$K$2:$K${LKN}'), ('PayStd', f'Lookups!$L$2:$L${LKN}')):
    name(n, ref)

# ---------- Clean (one formula row per raw row) ----------
head = ['Raw row', 'Date', 'Invoice', 'Branch', 'Customer', 'Product', 'Category', 'Qty', 'Amount (KES)', 'Payment', 'Type', 'Customer note',
        'Left out because', 'Duplicate key', 'Times seen', 'Status', 'First line of invoice', 'Fix list no.', 'New name no.',
        'Date text (helper)', 'Year (helper)', 'Month (helper)', 'Day (helper)', 'Value to fix (helper)']
cl.append(head)
nbsp = 'SUBSTITUTE({x}&"",CHAR(160)," ")'
for r in range(2, LAST + 1):
    R = lambda c: f'Raw_export!{c}{r}'
    trim = lambda c: f'TRIM({nbsp.format(x=R(c))})'
    g = lambda body: f'=IF($A{r}="","",{body})'
    row = [
        f'=IF(COUNTA(Raw_export!A{r}:H{r})=0,"",ROW())',
        g(f'IF(OR(U{r}="",V{r}="",W{r}=""),"",IF(AND(V{r}>=1,V{r}<=12,W{r}>=1,W{r}<=31,U{r}>=2000),IF(DAY(DATE(U{r},V{r},W{r}))=W{r},DATE(U{r},V{r},W{r}),""),""))'),
        g(f'UPPER({trim("B")})'),
        g(f'IFERROR(INDEX(BrStd,MATCH({trim("C")},BrKey,0)),"")'),
        g(f'IFERROR(INDEX(CuStd,MATCH({trim("D")},CuKey,0)),PROPER({trim("D")}))'),
        g(f'IFERROR(INDEX(PrStd,MATCH({trim("E")},PrKey,0)),"")'),
        g(f'IFERROR(INDEX(PrCat,MATCH({trim("E")},PrKey,0)),"")'),
        g(f'IFERROR(IF(ISNUMBER({R("F")}),{R("F")},VALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(LOWER({nbsp.format(x=R("F"))}),"pcs",""),",","")," ",""))),"")'),
        g(f'IFERROR(IF(ISNUMBER({R("G")}),{R("G")},VALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER({nbsp.format(x=R("G"))}),"KES",""),"KSH",""),",","")," ",""))),"")'),
        g(f'IFERROR(INDEX(PayStd,MATCH({trim("H")},PayKey,0)),"Other")'),
        g(f'IF(I{r}="","",IF(I{r}<0,"Return","Sale"))'),
        g(f'IF(AND(P{r}="Used",ISNA(MATCH({trim("D")},CuKey,0))),"New customer name","")'),
        g(f'IF(B{r}="","Bad date",IF(I{r}="","Missing amount",IF(D{r}="","Unmapped branch",IF(F{r}="","Unmapped product",IF(O{r}>1,"Duplicate","")))))'),
        g(f'IF(AND(B{r}<>"",I{r}<>"",D{r}<>"",F{r}<>""),C{r}&"|"&B{r}&"|"&F{r}&"|"&H{r}&"|"&I{r},"")'),
        g(f'IF(N{r}="",0,COUNTIF($N$2:N{r},N{r}))'),
        g(f'IF(M{r}="","Used","Excluded: "&M{r})'),
        g(f'IF(AND(P{r}="Used",K{r}="Sale",COUNTIFS($C$2:C{r},C{r},$P$2:P{r},"Used",$K$2:K{r},"Sale")=1),1,0)'),
        g(f'IF(X{r}="","",IF(COUNTIF($X$2:X{r},X{r})=1,COUNT($R$1:R{r-1})+1,""))'),
        g(f'IF(L{r}="New customer name",IF(COUNTIFS($E$2:E{r},E{r},$L$2:L{r},"New customer name")=1,COUNT($S$1:S{r-1})+1,""),"")'),
        g(f'IF(ISNUMBER({R("A")}),"",TRIM({nbsp.format(x=R("A"))}))'),
        g(f'IFERROR(IF(ISNUMBER({R("A")}),YEAR({R("A")}),IF(MID(T{r},5,1)="-",VALUE(LEFT(T{r},4)),IF(OR(MID(T{r},3,1)="/",MID(T{r},3,1)="-"),VALUE(RIGHT(T{r},4)),""))),"")'),
        g(f'IFERROR(IF(ISNUMBER({R("A")}),MONTH({R("A")}),IF(MID(T{r},5,1)="-",VALUE(MID(T{r},6,2)),IF(MID(T{r},3,1)="/",VALUE(MID(T{r},4,2)),'
          f'IF(MID(T{r},3,1)="-",MATCH(UPPER(MID(T{r},4,3)),{{"JAN","FEB","MAR","APR","MAY","JUN","JUL","AUG","SEP","OCT","NOV","DEC"}},0),"")))),"")'),
        g(f'IFERROR(IF(ISNUMBER({R("A")}),DAY({R("A")}),IF(MID(T{r},5,1)="-",VALUE(RIGHT(T{r},2)),IF(OR(MID(T{r},3,1)="/",MID(T{r},3,1)="-"),VALUE(LEFT(T{r},2)),""))),"")'),
        g(f'IF(M{r}="Unmapped branch",{trim("C")},IF(M{r}="Unmapped product",{trim("E")},""))'),
    ]
    cl.append(row)
# helper column letters are shifted by one: Date text = T, Year = U, Month = V, Day = W (see head)
fm = {2: DATE, 8: '#,##0', 9: '#,##0.00'}
for row in cl.iter_rows(min_row=2):
    for c in row:
        c.font = F(size=10)
        if c.column in fm: c.number_format = fm[c.column]
for c in range(1, len(head) + 1):
    cell = cl.cell(1, c); cell.font = F(size=10, bold=True, color='FFFFFF'); cell.fill = fill(NAVY if c <= 16 else '5B6572')
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
cl.row_dimensions[1].height = 32
for i, w in enumerate([7, 12, 12, 11, 28, 26, 14, 7, 13, 14, 8, 17, 16, 30, 7, 20, 9, 8, 8, 14, 7, 7, 7, 22]):
    cl.column_dimensions[cl.cell(1, i + 1).column_letter].width = w
cl.freeze_panes = 'C2'; cl.auto_filter.ref = f'A1:X{LAST}'
cl.conditional_formatting.add(f'A2:P{LAST}', FormulaRule(formula=['LEFT($P2,8)="Excluded"'], fill=fill('F8D3CD')))
cl.conditional_formatting.add(f'L2:L{LAST}', FormulaRule(formula=['$L2<>""'], fill=fill('FFF2CC')))

for n, c in (('CleanDate', 'B'), ('CleanBranch', 'D'), ('CleanCust', 'E'), ('CleanProd', 'F'), ('CleanCat', 'G'), ('CleanQty', 'H'), ('CleanAmt', 'I'),
             ('CleanPay', 'J'), ('CleanType', 'K'), ('CleanReason', 'M'), ('CleanStatus', 'P'), ('CleanInv1', 'Q')):
    name(n, f'Clean!${c}$2:${c}${LAST}')

# ---------- Lists (standard names, with this month's sales next to them) ----------
def list_head(col, texts):
    for j, t in enumerate(texts):
        c = ls.cell(1, col + j, t); c.font = F(size=10, bold=True, color='FFFFFF'); c.fill = fill(NAVY); c.alignment = Alignment(wrap_text=True, horizontal='center')
        ls.column_dimensions[c.column_letter].width = 24 if j == 0 else 15
list_head(1, ['Branch', 'Net sales, report month', 'Net sales, last month', 'Gross sales (month)', 'Returns (month)', 'Invoices (month)'])
list_head(8, ['Customer', 'Net sales, report month', 'Lines'])
list_head(12, ['Product', 'Category', 'Net sales, report month', 'Units'])
list_head(17, ['Payment method', 'Net sales, report month'])
ls.row_dimensions[1].height = 32
dm = lambda s: f'CleanDate,">="&{s}Start,CleanDate,"<="&{s}End'
for i in range(2, 12):                                                       # up to 10 branches
    if i - 2 < len(STD_BR): ls.cell(i, 1, STD_BR[i - 2])
    a = f'A{i}'
    for j, formula in enumerate([
        f'=IF({a}="","",SUMIFS(CleanAmt,CleanStatus,"Used",CleanBranch,{a},{dm("Month")}))',
        f'=IF({a}="","",SUMIFS(CleanAmt,CleanStatus,"Used",CleanBranch,{a},{dm("Prev")}))',
        f'=IF({a}="","",SUMIFS(CleanAmt,CleanStatus,"Used",CleanType,"Sale",CleanBranch,{a},{dm("Month")}))',
        f'=IF({a}="","",SUMIFS(CleanAmt,CleanStatus,"Used",CleanType,"Return",CleanBranch,{a},{dm("Month")}))',
        f'=IF({a}="","",SUMIFS(CleanInv1,CleanBranch,{a},{dm("Month")}))'], 2):
        ls.cell(i, j).value = formula
for i in range(2, 42):                                                       # up to 40 customers
    if i - 2 < len(STD_CU): ls.cell(i, 8, STD_CU[i - 2])
    a = f'H{i}'
    ls.cell(i, 9).value = f'=IF({a}="","",SUMIFS(CleanAmt,CleanStatus,"Used",CleanCust,{a},{dm("Month")}))'
    ls.cell(i, 10).value = f'=IF({a}="","",COUNTIFS(CleanStatus,"Used",CleanCust,{a},{dm("Month")}))'
for i in range(2, 32):                                                       # up to 30 products
    if i - 2 < len(STD_PR): ls.cell(i, 12, STD_PR[i - 2][0]); ls.cell(i, 13, STD_PR[i - 2][1])
    a = f'L{i}'
    ls.cell(i, 14).value = f'=IF({a}="","",SUMIFS(CleanAmt,CleanStatus,"Used",CleanProd,{a},{dm("Month")}))'
    ls.cell(i, 15).value = f'=IF({a}="","",SUMIFS(CleanQty,CleanStatus,"Used",CleanType,"Sale",CleanProd,{a},{dm("Month")}))'
for i in range(2, 9):
    if i - 2 < len(STD_PAY): ls.cell(i, 17, STD_PAY[i - 2])
    ls.cell(i, 18).value = f'=IF(Q{i}="","",SUMIFS(CleanAmt,CleanStatus,"Used",CleanPay,Q{i},{dm("Month")}))'
for row in ls.iter_rows(min_row=2):
    for c in row:
        c.font = F(size=10)
        if c.number_format == 'General' and c.column not in (1, 8, 12, 13, 17): c.number_format = NUM
ls.freeze_panes = 'A2'
name('LB', 'Lists!$A$2:$A$11')

# ---------- Report ----------
rp.sheet_view.showGridLines = False
rp.column_dimensions['A'].width = 2; rp.column_dimensions['B'].width = 24
for L in 'CDEFGHIJKLMN': rp.column_dimensions[L].width = 12.8
def put(ref, value, font=None, fmt=None, align=None, fl=None, border=None, ws=None):
    ws = ws or rp
    c = ws[ref]; c.value = value; c.font = font or F(size=10, color=INK)
    if fmt: c.number_format = fmt
    if align: c.alignment = Alignment(horizontal=align, vertical='center')
    if fl: c.fill = fl
    if border: c.border = border
    return c
head_ = lambda ref, text: put(ref, text, F(size=12, bold=True, color=NAVY))
for L in 'BCDEFGHIJKLMN': rp[f'{L}2'].fill = fill(NAVY); rp[f'{L}3'].fill = fill(NAVY)
put('B2', 'Monthly sales report', F(size=18, bold=True, color='FFFFFF'), fl=fill(NAVY), align='left')
put('B3', '="Wholesale distributor, five depots, KES. "&TEXT(MonthStart,"mmmm yyyy")&". Made-up data."', F(size=10, color='D6E0F5'), fl=fill(NAVY))
rp.row_dimensions[2].height = 28
inp = fill('FFF2CC')
put('B5', 'Report month', F(size=10, bold=True), align='right')
put('C5', date(2026, 11, 1), F(size=11, bold=True, color='0000FF'), fmt='mmmm yyyy', fl=inp, align='center'); rp['D5'].fill = inp; rp.merge_cells('C5:D5')
put('E5', 'Type any date in the month you want. The report and every table follow it.', F(size=9, italic=True, color=MUTED))
dv = DataValidation(type='date', operator='between', formula1='46023', formula2='47118'); dv.showErrorMessage = True; rp.add_data_validation(dv); dv.add('C5')
name('MonthStart', 'Calc!$B$1'); name('MonthEnd', 'Calc!$B$2'); name('PrevStart', 'Calc!$B$3'); name('PrevEnd', 'Calc!$B$4')
ca['A1'], ca['B1'] = 'Month start', '=DATE(YEAR(Report!$C$5),MONTH(Report!$C$5),1)'
ca['A2'], ca['B2'] = 'Month end', '=EOMONTH(B1,0)'
ca['A3'], ca['B3'] = 'Previous month start', '=EDATE(B1,-1)'
ca['A4'], ca['B4'] = 'Previous month end', '=EOMONTH(B3,0)'
for r in range(1, 5): ca[f'B{r}'].number_format = DATE
ca['A6'], ca['B6'], ca['C6'] = 'Day', 'Net sales (KES)', 'Date'
for d in range(1, 32):
    r = 6 + d
    ca[f'A{r}'] = f'=IF({d}<=DAY(MonthEnd),{d},"")'
    ca[f'C{r}'] = f'=IF({d}<=DAY(MonthEnd),MonthStart+{d - 1},"")'
    ca[f'B{r}'] = f'=IF(C{r}="",0,SUMIFS(CleanAmt,CleanStatus,"Used",CleanDate,C{r}))'; ca[f'C{r}'].number_format = DATE
ca['E6'], ca['F6'] = 'Category', 'Net sales (KES)'
for i, c in enumerate(CATS):
    ca[f'E{7 + i}'] = c
    ca[f'F{7 + i}'] = f'=SUMIFS(CleanAmt,CleanStatus,"Used",CleanCat,E{7 + i},{dm("Month")})'
for row in ca.iter_rows():
    for c in row: c.font = F(size=10, bold=c.row in (6,) )
for col, w in zip('ABCDEF', (22, 16, 12, 4, 18, 16)): ca.column_dimensions[col].width = w

net = f'SUMIFS(CleanAmt,CleanStatus,"Used",{dm("Month")})'
kpis = [('Net sales (KES)', f'={net}', NUM),
        ('Gross sales', f'=SUMIFS(CleanAmt,CleanStatus,"Used",CleanType,"Sale",{dm("Month")})', NUM),
        ('Returns (credit notes)', f'=SUMIFS(CleanAmt,CleanStatus,"Used",CleanType,"Return",{dm("Month")})', NUM),
        ('Invoices', f'=SUMIFS(CleanInv1,{dm("Month")})', NUM),
        ('Average invoice (KES)', '=IFERROR(D9/J9,0)', NUM),
        ('Change on last month', f'=IF(%s=0,"n/a",{net}/%s-1)' % (f'SUMIFS(CleanAmt,CleanStatus,"Used",{dm("Prev")})', f'SUMIFS(CleanAmt,CleanStatus,"Used",{dm("Prev")})'), GROW)]
tile = fill('EEF2FA')
for (label, formula, fmt), (a, b) in zip(kpis, ('BC', 'DE', 'FG', 'HI', 'JK', 'LM')):
    for L in (a, b): rp[f'{L}8'].fill = tile; rp[f'{L}9'].fill = tile
    put(f'{a}8', label, F(size=9, color=MUTED), fl=tile, align='center'); rp.merge_cells(f'{a}8:{b}8')
    put(f'{a}9', formula, F(size=18, bold=True, color=NAVY), fmt=fmt, fl=tile, align='center'); rp.merge_cells(f'{a}9:{b}9')
rp.row_dimensions[9].height = 32
# KPI formulas that point at neighbours: Gross is D..E? fix references (tiles: B Net, D Gross, F Returns, H Invoices, J Average, L Change)
rp['J9'].value = '=IFERROR(D9/H9,0)'; rp['F9'].font = F(size=18, bold=True, color=RED)

head_('B11', 'Net sales by day (KES)'); head_('H11', 'Net sales by product category (KES)')
head_('B25', 'Branches')
def thead(top, left, heads):
    for i, h in enumerate(heads):
        L = chr(ord(left) + i)
        put(f'{L}{top}', h, F(size=9, bold=True, color=MUTED), border=Border(bottom=Side(style='medium', color=NAVY)))
        rp[f'{L}{top}'].alignment = Alignment(horizontal='left' if i == 0 else 'right', vertical='center', wrap_text=True)
    rp.row_dimensions[top].height = 26
thead(26, 'B', ['Branch', 'Net sales', 'Share', 'Last month', 'Change', 'Gross sales', 'Returns', 'Invoices'])
for i in range(6):
    r = 28 + i; s = 2 + i
    f = F(size=10, color=INK)
    put(f'B{r}', f'=IF(Lists!A{s}="","",Lists!A{s})', f, border=under)
    put(f'C{r}', f'=IF(B{r}="","",Lists!B{s})', f, NUM, border=under)
    put(f'D{r}', f'=IF(B{r}="","",IFERROR(C{r}/$C$27,0))', f, PCT, border=under)
    put(f'E{r}', f'=IF(B{r}="","",Lists!C{s})', f, NUM, border=under)
    put(f'F{r}', f'=IF(B{r}="","",IF(E{r}=0,"n/a",C{r}/E{r}-1))', f, GROW, border=under); rp[f'F{r}'].alignment = Alignment(horizontal='right')
    put(f'G{r}', f'=IF(B{r}="","",Lists!D{s})', f, NUM, border=under)
    put(f'H{r}', f'=IF(B{r}="","",Lists!E{s})', f, NUM, border=under)
    put(f'I{r}', f'=IF(B{r}="","",Lists!F{s})', f, NUM, border=under)
fb = F(size=10, bold=True)
put('B27', 'All branches', fb, border=under)
for L, fmt in (('C', NUM), ('E', NUM), ('G', NUM), ('H', NUM), ('I', NUM)):
    put(f'{L}27', f'=SUM({L}28:{L}33)', fb, fmt, border=under)
put('D27', '=IFERROR(C27/$C$27,0)', fb, PCT, border=under)
put('F27', '=IF(E27=0,"n/a",C27/E27-1)', fb, GROW, border=under); rp['F27'].alignment = Alignment(horizontal='right')
for L in 'BCDEFGHI': rp[f'{L}27'].fill = fill('F4F6FA')
rp.conditional_formatting.add('F27:F33', FormulaRule(formula=['AND(ISNUMBER(F27),F27<0)'], font=Font(color=RED, bold=True)))

head_('B35', 'Top 8 products'); head_('H35', 'Top 5 customers')
thead(36, 'B', ['Product', 'Category', 'Net sales', 'Share', 'Units'])
for k in range(1, 9):
    r = 36 + k
    sc = f'LARGE(Calc!$H$7:$H$36,{k})'
    m = f'MATCH({sc},Calc!$H$7:$H$36,0)'
    put(f'B{r}', f'=IFERROR(INDEX(Lists!$L$2:$L$31,{m}),"")', border=under)
    put(f'C{r}', f'=IFERROR(INDEX(Lists!$M$2:$M$31,{m}),"")', border=under)
    put(f'D{r}', f'=IFERROR(INDEX(Lists!$N$2:$N$31,{m}),"")', fmt=NUM, border=under)
    put(f'E{r}', f'=IFERROR(D{r}/$C$27,0)', fmt=PCT, border=under)
    put(f'F{r}', f'=IFERROR(INDEX(Lists!$O$2:$O$31,{m}),"")', fmt=NUM, border=under)
thead(36, 'H', ['Customer', '', 'Net sales', 'Share', 'Lines']); rp.merge_cells('H36:I36')
for k in range(1, 6):
    r = 36 + k
    sc = f'LARGE(Calc!$I$7:$I$46,{k})'
    m = f'MATCH({sc},Calc!$I$7:$I$46,0)'
    put(f'H{r}', f'=IFERROR(INDEX(Lists!$H$2:$H$41,{m}),"")', border=under); rp[f'I{r}'].border = under; rp.merge_cells(f'H{r}:I{r}')
    put(f'J{r}', f'=IFERROR(INDEX(Lists!$I$2:$I$41,{m}),"")', fmt=NUM, border=under)
    put(f'K{r}', f'=IFERROR(J{r}/$C$27,0)', fmt=PCT, border=under)
    put(f'L{r}', f'=IFERROR(INDEX(Lists!$J$2:$J$41,{m}),"")', fmt=NUM, border=under)
head_('H44', 'Payment methods')
thead(45, 'H', ['Method', '', 'Net sales', 'Share']); rp.merge_cells('H45:I45')
for i in range(5):
    r = 46 + i
    put(f'H{r}', f'=IF(Lists!Q{2 + i}="","",Lists!Q{2 + i})', border=under); rp[f'I{r}'].border = under; rp.merge_cells(f'H{r}:I{r}')
    put(f'J{r}', f'=IF(H{r}="","",Lists!R{2 + i})', fmt=NUM, border=under)
    put(f'K{r}', f'=IF(H{r}="","",IFERROR(J{r}/$C$27,0))', fmt=PCT, border=under)
# tie-break helper columns on Calc (rank scores for top lists)
ca['H6'], ca['I6'] = 'Product score', 'Customer score'
for i in range(2, 32):
    ca[f'H{i + 5}'] = f'=IF(Lists!N{i}="",0,IF(Lists!N{i}>0,Lists!N{i}+ROW()/1000000,0))'
for i in range(2, 42):
    ca[f'I{i + 5}'] = f'=IF(Lists!I{i}="",0,IF(Lists!I{i}>0,Lists!I{i}+ROW()/1000000,0))'

put('B52', '=IF(Checks!C6=0,"",TEXT(Checks!C6,"#,##0")&" rows were exported. "&TEXT(Checks!C7,"#,##0")&" were used and "&TEXT(Checks!C8,"#,##0")&" were left out as duplicates or problems. See the Checks tab.")',
    F(size=9, italic=True, color=MUTED))
put('B10', '=IFERROR(INDEX($B$28:$B$33,MATCH(MAX($C$28:$C$33),$C$28:$C$33,0))&" sold the most: KES "&TEXT(MAX($C$28:$C$33),"#,##0")&" ("&TEXT(MAX($C$28:$C$33)/$C$27,"0%")&" of net sales). "&IF(ISNUMBER($L$9),"Net sales are "&IF($L$9>=0,"up ","down ")&TEXT(ABS($L$9),"0.0%")&" on "&TEXT(PrevStart,"mmmm")&". ","")&"The best product was "&$B$37&".","")',
    F(size=11, bold=True, color=NAVY))
rp['B10'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True); rp.merge_cells('B10:N10'); rp.row_dimensions[10].height = 30

# charts
bar = BarChart(); bar.type = 'col'; bar.height, bar.width = 6.6, 15.6
bar.add_data(Reference(ca, min_col=2, min_row=6, max_row=37), titles_from_data=True)
bar.set_categories(Reference(ca, min_col=1, min_row=7, max_row=37))
bar.series[0].graphicalProperties.solidFill = BLUE; bar.legend = None; bar.gapWidth = 40; bar.y_axis.scaling.min = 0
bar.y_axis.number_format = '#,##0,"K"'; bar.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill='E6E6E6'))
bar.x_axis.delete = False; bar.y_axis.delete = False; bar.roundedCorners = False
rp.add_chart(bar, 'B12')
bar2 = BarChart(); bar2.type = 'bar'; bar2.height, bar2.width = 6.6, 15.6
bar2.add_data(Reference(ca, min_col=6, min_row=6, max_row=6 + len(CATS)), titles_from_data=True)
bar2.set_categories(Reference(ca, min_col=5, min_row=7, max_row=6 + len(CATS)))
bar2.series[0].graphicalProperties.solidFill = ORANGE; bar2.legend = None; bar2.gapWidth = 55
bar2.x_axis.scaling.orientation = 'maxMin'; bar2.y_axis.crosses = 'max'; bar2.y_axis.scaling.min = 0
bar2.y_axis.number_format = '#,##0,"K"'; bar2.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill='E6E6E6'))
bar2.x_axis.delete = False; bar2.y_axis.delete = False; bar2.roundedCorners = False
rp.add_chart(bar2, 'H12')
rp.print_area = 'A1:N52'; rp.page_setup.orientation = 'portrait'; rp.page_setup.paperSize = 9
rp.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True); rp.page_setup.fitToWidth = 1; rp.page_setup.fitToHeight = 1
rp.page_margins.left = rp.page_margins.right = rp.page_margins.top = rp.page_margins.bottom = 0.25

# ---------- Checks ----------
ck.sheet_view.showGridLines = False
ck.column_dimensions['A'].width = 2; ck.column_dimensions['B'].width = 62
for L, w in zip('CDEF', (16, 16, 20, 14)): ck.column_dimensions[L].width = w
def cput(ref, v, font=None, fmt=None, align=None, fl=None, border=None): return put(ref, v, font, fmt, align, fl, border, ws=ck)
for L in 'BCDEF': ck[f'{L}2'].fill = fill(NAVY)
cput('B2', 'What the cleaning did to this export', F(size=16, bold=True, color='FFFFFF'), fl=fill(NAVY))
ck.row_dimensions[2].height = 26
hb = Border(bottom=Side(style='medium', color=NAVY))
cput('B4', 'Row by row', F(size=12, bold=True, color=NAVY))
cput('B5', 'Step', F(size=9, bold=True, color=MUTED), border=hb)
cput('C5', 'Rows', F(size=9, bold=True, color=MUTED), border=hb, align='right')
cput('D5', 'Share', F(size=9, bold=True, color=MUTED), border=hb, align='right')
steps = [('Rows in the export', '=COUNT(Clean!$A$2:$A$' + str(LAST) + ')'), ('Rows used in the report', '=COUNTIF(CleanStatus,"Used")'),
         ('Rows left out', '=C6-C7'),
         ('   Duplicate (same invoice, date, product, quantity, amount)', '=COUNTIF(CleanReason,"Duplicate")'),
         ('   Date missing or not a real date', '=COUNTIF(CleanReason,"Bad date")'),
         ('   Amount missing', '=COUNTIF(CleanReason,"Missing amount")'),
         ('   Branch not in the Lookups tab', '=COUNTIF(CleanReason,"Unmapped branch")'),
         ('   Product not in the Lookups tab', '=COUNTIF(CleanReason,"Unmapped product")'),
         ('Rows used, with a customer name not in the Lookups tab', '=COUNTIF(Clean!$L$2:$L$' + str(LAST) + ',"New customer name")')]
for i, (t, f) in enumerate(steps):
    r = 6 + i; bold = not t.startswith('   ')
    cput(f'B{r}', t, F(size=10, bold=bold), border=under); cput(f'C{r}', f, F(size=10, bold=bold), NUM, border=under)
    cput(f'D{r}', f'=IFERROR(C{r}/$C$6,0)', F(size=10, color=MUTED), PCT, border=under)
cput('B16', 'Before and after', F(size=12, bold=True, color=NAVY))
for L, t in zip('BCDE', ('', 'As exported', 'After cleaning', 'Difference')):
    cput(f'{L}17', t, F(size=9, bold=True, color=MUTED), border=hb, align='left' if L == 'B' else 'right')
dist = lambda sh, col: f'SUMPRODUCT(({sh}!${col}$2:${col}${LAST}<>"")/COUNTIF({sh}!${col}$2:${col}${LAST},{sh}!${col}$2:${col}${LAST}&""))'
ba = [('Different branch spellings', f'={dist("Raw_export", "C")}', f'={dist("Clean", "D")}', NUM),
      ('Different customer spellings (after: standard names plus new names)', f'={dist("Raw_export", "D")}', f'={dist("Clean", "E")}', NUM),
      ('Different product spellings', f'={dist("Raw_export", "E")}', f'={dist("Clean", "F")}', NUM),
      ('Total of the Amount column, all months (KES)', f'=SUM(Raw_export!$G$2:$G${LAST})', '=SUMIFS(CleanAmt,CleanStatus,"Used")', NUM)]
for i, (t, a_, b_, fmt) in enumerate(ba):
    r = 18 + i
    cput(f'B{r}', t, border=under); cput(f'C{r}', a_, fmt=fmt, border=under); cput(f'D{r}', b_, fmt=fmt, border=under)
    cput(f'E{r}', f'=D{r}-C{r}', fmt='+#,##0;-#,##0;0', border=under)
cput('B22', 'The raw total is what SUM gives on the Amount column as exported. It skips amounts saved as text and counts duplicate lines. The cleaned total fixes both and leaves out lines with a problem. '
            'New customer names stay in the report under a tidied-up spelling, because the workbook does not guess which customer a misspelt name means.',
     F(size=8, italic=True, color=MUTED))
ck.merge_cells('B22:F22'); ck['B22'].alignment = Alignment(wrap_text=True, vertical='top'); ck.row_dimensions[22].height = 36

cput('B24', 'Fix list: add each value to the Lookups tab and its rows join the report', F(size=12, bold=True, color=NAVY))
for L, t in zip('BCDEF', ('Value as exported', 'Type', 'Rows', 'Sales held back (KES)', 'First raw row')):
    cput(f'{L}25', t, F(size=9, bold=True, color=MUTED), border=hb, align='left' if L in 'BC' else 'right')
for k in range(1, 9):
    r = 25 + k
    m = f'MATCH({k},Clean!$R$2:$R${LAST},0)'
    cput(f'B{r}', f'=IFERROR(INDEX(Clean!$X$2:$X${LAST},{m}),"")', border=under)
    cput(f'C{r}', f'=IFERROR(IF(INDEX(Clean!$M$2:$M${LAST},{m})="Unmapped branch","Branch","Product"),"")', border=under)
    cput(f'D{r}', f'=IF(B{r}="","",COUNTIF(Clean!$X$2:$X${LAST},B{r}))', fmt=NUM, border=under)
    cput(f'E{r}', f'=IF(B{r}="","",SUMIFS(Clean!$I$2:$I${LAST},Clean!$X$2:$X${LAST},B{r}))', fmt=NUM, border=under)
    cput(f'F{r}', f'=IFERROR(INDEX(Clean!$A$2:$A${LAST},{m}),"")', fmt='0', border=under)
cput('B34', '=IF(MAX(Clean!$R$2:$R$' + str(LAST) + ')>8,"Showing 8 of "&MAX(Clean!$R$2:$R$' + str(LAST) + ')&" values.","")', F(size=8, italic=True, color=MUTED))

cput('B36', '="New customer names kept in the report: "&MAX(Clean!$S$2:$S$' + str(LAST) + ')&" different names. Check the spelling, then add them to Lookups."', F(size=12, bold=True, color=NAVY))
for L, t in zip('BCDEF', ('Name after cleaning', 'Type', 'Rows', 'Sales (KES)', 'First raw row')):
    cput(f'{L}37', t, F(size=9, bold=True, color=MUTED), border=hb, align='left' if L in 'BC' else 'right')
for k in range(1, 16):
    r = 37 + k
    m = f'MATCH({k},Clean!$S$2:$S${LAST},0)'
    cput(f'B{r}', f'=IFERROR(INDEX(Clean!$E$2:$E${LAST},{m}),"")', border=under)
    cput(f'C{r}', f'=IF(B{r}="","","Customer")', border=under)
    cput(f'D{r}', f'=IF(B{r}="","",COUNTIFS(Clean!$E$2:$E${LAST},B{r},Clean!$L$2:$L${LAST},"New customer name"))', fmt=NUM, border=under)
    cput(f'E{r}', f'=IF(B{r}="","",SUMIFS(Clean!$I$2:$I${LAST},Clean!$E$2:$E${LAST},B{r},Clean!$L$2:$L${LAST},"New customer name"))', fmt=NUM, border=under)
    cput(f'F{r}', f'=IFERROR(INDEX(Clean!$A$2:$A${LAST},{m}),"")', fmt='0', border=under)
cput('B53', '=IF(MAX(Clean!$S$2:$S$' + str(LAST) + ')>15,"Showing the first 15 of "&MAX(Clean!$S$2:$S$' + str(LAST) + ')&" names. Filter the Clean tab on Customer note to see all of them.","")', F(size=8, italic=True, color=MUTED))
ck.print_area = 'A1:F54'; ck.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ck.page_setup.fitToWidth = 1; ck.page_setup.fitToHeight = 1; ck.page_setup.paperSize = 9; ck.page_setup.orientation = 'portrait'
ck.page_margins.left = ck.page_margins.right = ck.page_margins.top = ck.page_margins.bottom = 0.3

# ---------- About ----------
ab.sheet_view.showGridLines = False
ab.column_dimensions['A'].width = 26; ab.column_dimensions['B'].width = 105
about = [
 ('Monthly report that cleans itself', None, 'title'),
 ('What it is', 'An Excel workbook that turns a messy monthly sales export into a one-page report. You paste the export in, and the cleaning and the report update on their own. No macros, links or add-ins.', ''),
 ('The business problem', 'A wholesale distributor with five depots exports its sales from an old accounting system. The file has dates in four formats, amounts saved as text, branch, customer and product names spelled many ways, credit notes, and lines exported twice. Someone spends a day each month fixing it before the numbers can be trusted.', ''),
 ('The data', 'Made up for a portfolio project. No real company, brand or customer is used. Two months of sales (October and November 2026), 2,367 exported lines, with known errors planted so that the cleaning could be checked line by line.', ''),
 ('How to use it', '1) Paste the new export into the Raw_export tab, columns A to H from row 2. 2) On the Report tab, type any date in the month you want. 3) Read the Checks tab: it shows what was left out and which new spellings need adding to the Lookups tab. 4) Add each new spelling to the Lookups tab, next to the standard name it belongs to, and the rows join the report. A brand-new branch, customer or product also needs its standard name typed once in the next empty row of the Lists tab.', ''),
 ('', None, 'gap'),
 ('What the cleaning does (Clean tab, one row for each exported line)', None, 'section'),
 ('Dates', 'Reads real dates and text dates written as 2026-11-04, 04/11/2026 or 04-Nov-2026 (day first). Impossible dates such as 31/11/2026 are rejected, not rolled into the next month.', ''),
 ('Names', 'Trims spaces (including hard spaces), ignores capitals, and looks up the standard branch, customer, product and payment method in the Lookups tab. Unknown branches and products are left out and listed on Checks. Unknown customers are kept under a tidied-up name and listed on Checks.', ''),
 ('Numbers', 'Reads quantities such as "12 pcs" and amounts such as "KES 12,500.00", "12,500" and "Ksh 12500". Blank amounts and dashes are left out. Negative amounts are credit notes and are shown as returns.', ''),
 ('Duplicates', 'A line is a duplicate when an earlier line has the same invoice, date, product, quantity and amount once cleaned. The first one stays. Variants such as a lower-case invoice number or an amount written as text are caught too.', ''),
 ('Order of reasons', 'When a line has more than one problem, the first of these is shown: bad date, missing amount, unknown branch, unknown product, duplicate.', ''),
 ('', None, 'gap'),
 ('Checking', None, 'section'),
 ('How it was checked', 'Each exported line was made from a known correct line. All 2,367 cleaned lines (date, invoice, branch, customer, product, category, quantity, amount, payment, type and status) were compared with the known answers in Python, and the report totals for each branch and month were compared too.', ''),
 ('Limits', 'The workbook handles up to 3,000 exported lines. The report shows up to six branches, 30 products, 40 customers, five payment methods and five product categories. Dates are read day first. If a depot uses another date style, the Clean tab needs one more rule. A new spelling of a name that already exists needs no formulas, only a new row in Lookups.', ''),
 ('Author', 'Victor Orebo, data analyst, Nairobi. sites.google.com/view/victororebo', ''),
]
for i, (a, b, kind) in enumerate(about, 1):
    ca_ = ab.cell(i, 1, a); cb = ab.cell(i, 2, b)
    ca_.font = F(size=16 if kind == 'title' else 11 if kind == 'section' else 10, bold=kind in ('title', 'section') or bool(b), color=NAVY if kind in ('title', 'section') else INK)
    cb.font = F(size=10); cb.alignment = Alignment(wrap_text=True, vertical='top'); ca_.alignment = Alignment(vertical='top', wrap_text=kind not in ('title', 'section'))
    if kind == 'title': ab.row_dimensions[i].height = 26
    if b: ab.row_dimensions[i].height = max(15, 14 * math.ceil(len(b) / 112))

ab.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True); ab.page_setup.fitToWidth = 1; ab.page_setup.fitToHeight = 0; ab.page_setup.orientation = 'landscape'; ab.page_setup.paperSize = 9
wb.properties.creator = 'Victor Orebo'; wb.properties.title = 'Monthly sales report that cleans itself'
wb.save(OUT)
print('saved', OUT, 'raw rows', len(raw))
