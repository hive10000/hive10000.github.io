#!/usr/bin/env python3
"""Build the free one-page change order form: Change_Order_Form_Free.xlsx

Usage: python3 make_free_co_form.py [output.xlsx]
Needs openpyxl. Sheets: "Change Order" (blank form), "Example" (filled in, fictional data), "Read Me".
The form is one printed page (US Letter, portrait). Input cells are unlocked; formula cells are locked.
Input cells are tinted yellow by conditional formatting while cell I4 is not "No", so the tint can be
switched off before printing. After any change here: rebuild, recalculate in LibreOffice, compare every
formula result with EXAMPLE_EXPECTED below, and copy the file to downloads/ in the repo.
"""
import sys, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Protection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1] if len(sys.argv) > 1 else 'Change_Order_Form_Free.xlsx'
PRODUCT_URL = 'https://hive10000.com/change-order-log-template.html'
GUIDE_URL = 'https://hive10000.com/guides/change-order-log-what-to-record.html'
PAGE_URL = 'https://hive10000.com/free-change-order-form-excel.html'

NAVY = '12263F'; AMBER = 'B87A00'; GREY = '5B6472'; LINE = 'B8BEC8'; YELLOW = 'FFF4C2'; BAND = 'EEF1F5'
MONEY = '$#,##0.00;-$#,##0.00'; DATE = 'mm/dd/yyyy'; PCT = '0.0%'
thin = Side(style='thin', color=LINE); med = Side(style='medium', color=NAVY); dbl = Side(style='double', color=NAVY)
LINE_ROWS = range(20, 28)          # 8 cost lines
TERMS = 'The contract is changed only as stated above. All other terms of the contract remain in effect.'

# The filled-in example. Fictional job; it is change order 002 from the guide at GUIDE_URL.
EXAMPLE = dict(
    company='Example Remodeling Co. (fictional)', addr='100 Example Street, Tampa, FL 33602',
    contact='(813) 555-0100   office@example.com', lic='License # CBC-0000000 (sample)',
    co='CO-002', date=datetime.date(2026, 9, 15),
    job='Kitchen remodel', jobaddr='200 Sample Avenue, Tampa, FL 33602', client='Pat and Jordan Sample',
    cdate=datetime.date(2026, 8, 17), reqby='Contractor',
    desc='Replace rotted subfloor at sink wall, 32 sq ft. Found after the old base cabinets came out. '
         'Sister two floor joists under the damaged area. Photos sent to the client on 9/15.',
    reason='Unforeseen condition',
    lines=[('Remove rotted subfloor and haul off, labor', 6, 'hr', 58.00),
           ('3/4 in. plywood subfloor', 2, 'sheet', 62.00),
           ('Lumber to sister two floor joists', 2, 'ea', 38.00),
           ('Install joists and subfloor, labor', 9, 'hr', 58.00),
           ('Fasteners, adhesive and moisture barrier', None, 'lot', 58.00),
           ('Dump fee', None, 'lot', 40.00)],
    markup=0.25, original=48500.00, previous=1180.00, days=2, before=datetime.date(2026, 10, 14),
    c_name='', k_name='')
# What the Example sheet must show after recalculation (checked by the test script, not used by the build).
EXAMPLE_EXPECTED = dict(F20=348.00, F21=124.00, F22=76.00, F23=522.00, F24=58.00, F25=40.00, F28=1168.00,
                        F29=292.00, F30=1460.00, F35=49680.00, F36=1460.00, F37=51140.00,
                        F42=datetime.date(2026, 10, 16))

def build_form(ws, data=None, highlight='Yes'):
    d = data or {}
    inputs = []                                   # cell ranges that are the user's to fill in
    def put(ref, value=None, bold=False, size=10.5, color='000000', align='left', valign='center', fmt=None, wrap=False, italic=False, indent=0):
        c = ws[ref]; c.value = value
        c.font = Font(name='Arial', size=size, bold=bold, color=color, italic=italic)
        c.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap, indent=indent)
        if fmt: c.number_format = fmt
        return c
    def inp(rng, value=None, merge=True, **kw):
        first = rng.split(':')[0]
        if ':' in rng and merge: ws.merge_cells(rng)
        c = put(first, value, **kw)
        for row in ws[rng] if ':' in rng else ((ws[rng],),):
            for cell in row: cell.protection = Protection(locked=False)
        inputs.append(rng); return c
    def box(rng, side=thin):
        for row in (ws[rng] if ':' in rng else ((ws[rng],),)):
            for cell in row: cell.border = Border(left=side, right=side, top=side, bottom=side)
    def section(row, text):
        ws.merge_cells(f'A{row}:F{row}')
        put(f'A{row}', text, bold=True, size=12, color=NAVY)
        for col in 'ABCDEF': ws[f'{col}{row}'].border = Border(bottom=med)
        ws.row_dimensions[row].height = 20

    for col, w in zip('ABCDEFGHI', (24, 23, 9, 9, 15, 17, 3, 46, 12)): ws.column_dimensions[col].width = w

    # header
    inp('A1:D1', d.get('company'), bold=True, size=17, color=NAVY); ws.row_dimensions[1].height = 27
    ws.merge_cells('E1:F1'); put('E1', 'CHANGE ORDER', bold=True, size=17, color=AMBER, align='right')
    inp('A2:D2', d.get('addr'), color=GREY); inp('A3:D3', d.get('contact'), color=GREY); inp('A4:D4', d.get('lic'), color=GREY)
    put('E2', 'CO number', bold=True, align='right'); inp('F2', d.get('co'), align='right'); box('F2')
    put('E3', 'Date issued', bold=True, align='right'); inp('F3', d.get('date'), align='right', fmt=DATE); box('F3')
    if not d:                                     # the blank form shows what goes in each header cell
        ws['A1'].value = 'Your Company Name'; ws['A2'].value = 'Street address, city, state, ZIP'
        ws['A3'].value = 'Phone and email'; ws['A4'].value = 'License number'
    # job
    section(6, 'Job')
    for r, label, key in ((7, 'Job name', 'job'), (8, 'Job address', 'jobaddr'), (9, 'Client', 'client')):
        put(f'A{r}', label, bold=True); inp(f'B{r}:F{r}', d.get(key)); box(f'B{r}:F{r}')
    put('A10', 'Contract date', bold=True); inp('B10', d.get('cdate'), fmt=DATE); box('B10')
    ws.merge_cells('C10:D10'); put('C10', 'Requested by', bold=True, align='right', indent=1); inp('E10:F10', d.get('reqby'), indent=1); box('E10:F10')
    # description
    section(12, 'Description of change')
    inp('A13:F15', d.get('desc'), wrap=True, valign='top'); box('A13:F15')
    for r in (13, 14, 15): ws.row_dimensions[r].height = 19
    put('A16', 'Reason for change', bold=True); inp('B16:F16', d.get('reason')); box('B16:F16')
    # cost
    section(18, 'Cost of this change')
    ws.merge_cells('A19:B19')
    for ref, text, al in (('A19', 'Item', 'left'), ('C19', 'Qty', 'right'), ('D19', '  Unit', 'left'), ('E19', 'Unit cost', 'right'), ('F19', 'Amount', 'right')):
        put(ref, text, bold=True, size=10, color='FFFFFF', align=al)
    for col in 'ABCDEF': ws[f'{col}19'].fill = PatternFill('solid', start_color=NAVY, end_color=NAVY)
    lines = d.get('lines', [])
    for i, r in enumerate(LINE_ROWS):
        item, qty, unit, cost = lines[i] if i < len(lines) else (None, None, None, None)
        inp(f'A{r}:B{r}', item); inp(f'C{r}', qty, align='right', fmt='#,##0.##'); inp(f'D{r}', unit, indent=1); inp(f'E{r}', cost, align='right', fmt=MONEY)
        put(f'F{r}', f'=IF(E{r}="","",ROUND(IF(C{r}="",1,C{r})*E{r},2))', align='right', fmt=MONEY)
        box(f'A{r}:F{r}')
    put('E28', 'Subtotal', bold=True, align='right'); put('F28', '=SUM(F20:F27)', align='right', fmt=MONEY); box('F28')
    ws.merge_cells('A29:D29'); put('A29', 'Markup on cost (overhead and profit)', bold=True, align='right')
    inp('E29', d.get('markup'), align='right', fmt=PCT); box('E29')
    put('F29', '=ROUND(F28*E29,2)', align='right', fmt=MONEY); box('F29')
    ws.merge_cells('A30:E30'); put('A30', 'Total for this change order (a credit is a negative number)', bold=True, align='right')
    put('F30', '=F28+F29', bold=True, align='right', fmt=MONEY); ws['F30'].border = Border(left=thin, right=thin, top=thin, bottom=med)
    # contract adjustment
    section(32, 'Contract adjustment')
    rows = ((33, 'Original contract amount', None, 'original'),
            (34, 'Change orders approved before this one (net)', None, 'previous'),
            (35, 'Contract amount before this change order', '=F33+F34', None),
            (36, 'This change order', '=F30', None),
            (37, 'New contract amount', '=F35+F36', None))
    for r, label, formula, key in rows:
        ws.merge_cells(f'A{r}:E{r}'); put(f'A{r}', label, bold=(r == 37))
        if formula: put(f'F{r}', formula, bold=(r == 37), align='right', fmt=MONEY)
        else: inp(f'F{r}', d.get(key), align='right', fmt=MONEY)
        box(f'F{r}')
    ws['F37'].border = Border(left=thin, right=thin, top=thin, bottom=dbl)
    # schedule
    section(39, 'Schedule')
    ws.merge_cells('A40:E40'); put('A40', 'Calendar days added by this change order (enter 0 if none)'); inp('F40', d.get('days'), align='right', fmt='0'); box('F40')
    ws.merge_cells('A41:E41'); put('A41', 'Completion date before this change order'); inp('F41', d.get('before'), align='right', fmt=DATE); box('F41')
    ws.merge_cells('A42:E42'); put('A42', 'New completion date', bold=True)
    put('F42', '=IF(OR(F40="",F41=""),"",F41+F40)', bold=True, align='right', fmt=DATE); box('F42')
    # terms and signatures
    inp('A44:F45', TERMS, wrap=True, valign='top', size=9.5, color=GREY)
    for r in (44, 45): ws.row_dimensions[r].height = 15
    put('A47', 'Contractor', bold=True, color=NAVY); put('D47', 'Client', bold=True, color=NAVY)
    for r, label, h in ((48, 'Signature', 30), (50, 'Printed name and title', 22), (52, 'Date', 22)):
        ws.row_dimensions[r].height = h
        ws.merge_cells(f'A{r}:B{r}'); ws.merge_cells(f'D{r}:F{r}')
        for col in 'AB': ws[f'{col}{r}'].border = Border(bottom=Side(style='thin', color='000000'))
        for col in 'DEF': ws[f'{col}{r}'].border = Border(bottom=Side(style='thin', color='000000'))
        ws[f'A{r}'].alignment = Alignment(vertical='bottom'); ws[f'D{r}'].alignment = Alignment(vertical='bottom')
        if r != 48:                               # printed name and date can be typed; the signature is by hand
            for rng in (f'A{r}:B{r}', f'D{r}:F{r}'):
                for row in ws[rng]:
                    for cell in row: cell.protection = Protection(locked=False)
                ws[rng.split(':')[0]].font = Font(name='Arial', size=10.5)
                inputs.append(rng)
        put(f'A{r+1}', label, size=8.5, color=GREY); put(f'D{r+1}', label, size=8.5, color=GREY)
        ws.row_dimensions[r + 1].height = 12
    if d.get('c_name'): ws['A50'].value = d['c_name']
    if d.get('k_name'): ws['D50'].value = d['k_name']

    # side panel, outside the print area
    def side(r, text, bold=False, color='000000', size=10, link=None):
        c = put(f'H{r}', text, bold=bold, color=color, size=size, wrap=True, valign='top')
        if link: c.hyperlink = link; c.font = Font(name='Arial', size=size, bold=True, color='0B4F9E', underline='single')
        return c
    side(1, 'How to use this form', bold=True, color=NAVY, size=12)
    side(2, 'Fill in the yellow cells. The other numbers are formulas.')
    side(3, 'This column does not print.', color=GREY)
    side(4, 'Show yellow on input cells (Yes or No)', bold=True)
    t = put('I4', highlight, bold=True, align='center'); t.protection = Protection(locked=False)
    t.fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW); box('I4')
    side(5, 'Set it to No before you print or save a PDF.', color=GREY)
    side(7, 'A line with a unit cost and no quantity counts as 1.')
    side(8, 'Enter a credit as a negative unit cost.')
    side(9, 'Enter tax or permit fees as their own lines.')
    side(10, 'Steps and notes are on the Read Me sheet.', color=GREY)
    side(12, 'More than one change order?', bold=True, color=NAVY, size=12)
    side(13, 'The Change Order Log keeps every change order on every job in one table, with running approved totals per job.')
    side(16, 'See the Change Order Log at hive10000.com', link=PRODUCT_URL)
    ws['H13'].alignment = Alignment(wrap_text=True, vertical='top'); ws.merge_cells('H13:I15')

    # validation
    def dv(kind, rngs, **kw):
        v = DataValidation(type=kind, allow_blank=True, **kw); ws.add_data_validation(v)
        for r in rngs: v.add(r)
        return v
    dv('list', ['E10'], formula1='"Client,General contractor,Architect,Inspector,Contractor"', showErrorMessage=False)
    dv('list', ['B16'], formula1='"Client request,Unforeseen condition,Design or plan change,Code or inspection requirement,Material substitution,Other"', showErrorMessage=False)
    dv('list', ['I4'], formula1='"Yes,No"', showErrorMessage=True, errorTitle='Yes or No', error='Enter Yes or No.')
    num = dict(operator='between', formula1='-100000000', formula2='100000000', showErrorMessage=True, errorTitle='Number needed', error='Enter a number. Use a minus sign for a credit.')
    dv('decimal', [f'C{LINE_ROWS[0]}:C{LINE_ROWS[-1]}', f'E{LINE_ROWS[0]}:E{LINE_ROWS[-1]}', 'F33', 'F34'], **num)
    dv('decimal', ['E29'], operator='between', formula1='0', formula2='1', showErrorMessage=True, errorTitle='Markup', error='Enter the markup as a percent from 0% to 100%, for example 20%.')
    dv('whole', ['F40'], operator='between', formula1='-3650', formula2='3650', showErrorMessage=True, errorTitle='Days', error='Enter a whole number of calendar days. Enter 0 if the schedule does not change.')
    dv('date', ['F3', 'B10', 'F41'], operator='greaterThan', formula1='36526', showErrorMessage=True, errorTitle='Date needed', error='Enter a date, for example 9/15/2026.')

    # yellow tint on input cells while I4 is not "No"
    fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW, bgColor=YELLOW)
    for rng in inputs:
        ws.conditional_formatting.add(rng, FormulaRule(formula=['$I$4<>"No"'], fill=fill))

    # page setup and protection
    ws.print_area = 'A1:F53'
    ws.page_setup.orientation = 'portrait'; ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.55; ws.page_margins.top = 0.55; ws.page_margins.bottom = 0.55
    ws.page_margins.header = ws.page_margins.footer = 0.3
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False
    ws.protection.sheet = True; ws.protection.formatColumns = False; ws.protection.formatRows = False
    return inputs

def build_readme(ws):
    ws.column_dimensions['A'].width = 108; ws.sheet_view.showGridLines = False
    rows = [
        ('Change Order Form (free)', 'h1'),
        ('A one-page change order form from Hive10000. Fill it in, print it or save it as a PDF, and get it signed.', 'p'),
        ('', 'p'),
        ('How to use it', 'h2'),
        ('1. Open the Change Order sheet. Yellow cells are yours to fill in. The other numbers are formulas.', 'p'),
        ('2. Enter your company details once at the top, then save a copy of the file as your own blank form.', 'p'),
        ('3. Give each change order its own number, in sequence. Do not reuse a number.', 'p'),
        ('4. Describe the change so that someone who was not there understands it: what, where and how much.', 'p'),
        ('5. List the cost lines. Quantity times unit cost gives the amount. A line with a unit cost and no quantity counts as 1.', 'p'),
        ('6. Enter your markup as a percent of cost. Leave it empty if the unit costs already include it.', 'p'),
        ('7. Enter the original contract amount and the net total of change orders approved before this one.', 'p'),
        ('8. Enter the calendar days this change adds (0 if none) and the completion date before the change.', 'p'),
        ('9. In cell I4 choose No to turn off the yellow, then print or save as a PDF. The form prints on one US Letter page.', 'p'),
        ('', 'p'),
        ('What the formulas do', 'h2'),
        ('Amount = quantity x unit cost, rounded to the cent.', 'p'),
        ('Subtotal = the sum of the amounts.', 'p'),
        ('Markup = subtotal x markup percent, rounded to the cent.', 'p'),
        ('Total for this change order = subtotal + markup. A credit is a negative number; enter it as a negative unit cost.', 'p'),
        ('Contract amount before this change order = original contract amount + change orders approved before this one.', 'p'),
        ('New contract amount = contract amount before this change order + this change order.', 'p'),
        ('New completion date = completion date before this change order + calendar days added.', 'p'),
        ('', 'p'),
        ('Things to know', 'h2'),
        ('The Example sheet shows the form filled in. The company, client, job and amounts on it are fictional.', 'p'),
        ('Sales tax, permit fees and similar charges are not calculated. Enter them as their own cost lines if they apply.', 'p'),
        ('The sentence above the signatures is a starting point. Edit it to match your contract.', 'p'),
        ('The sheets are protected with no password so a stray keystroke cannot break a formula.', 'p'),
        ('To change the layout in Excel, choose Review, then Unprotect Sheet.', 'p'),
        ('', 'p'),
        ('When one form is not enough', 'h2'),
        ('This file handles one change order at a time. It does not keep a list of them.', 'p'),
        ('The Hive10000 Change Order Log is a separate paid Excel workbook. It keeps a numbered log for 100 change orders with a status for each,', 'p'),
        ('running approved totals overall and per job, a Job Summary with the revised contract value, and a one-page form filled from the log.', 'p'),
        ('See the Change Order Log', 'link', PRODUCT_URL),
        ('Guide: what goes in a change order log, with a filled-in example', 'link', GUIDE_URL),
        ('Where this free form came from', 'link', PAGE_URL),
        ('', 'p'),
        ('License and notices', 'h2'),
        ('Free to use and change inside your own business, on any number of jobs. Do not resell or republish the file.', 'p'),
        ('Built with the assistance of AI tools and reviewed for formula accuracy. Sample data is fictional.', 'p'),
        ('Not accounting, legal or tax advice. A change order changes a contract. Read the change clause in your contract', 'p'),
        ('and ask a construction attorney when the money is large.', 'p'),
    ]
    for i, row in enumerate(rows, 1):
        text, kind = row[0], row[1]; c = ws.cell(row=i, column=1, value=text)
        if kind == 'h1': c.font = Font(name='Arial', size=17, bold=True, color=NAVY); ws.row_dimensions[i].height = 28
        elif kind == 'h2': c.font = Font(name='Arial', size=12, bold=True, color=NAVY); ws.row_dimensions[i].height = 20
        elif kind == 'link': c.hyperlink = row[2]; c.font = Font(name='Arial', size=10.5, bold=True, color='0B4F9E', underline='single')
        else: c.font = Font(name='Arial', size=10.5)
        c.alignment = Alignment(vertical='center')
    ws.page_setup.orientation = 'portrait'; ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.protection.sheet = True

def main():
    wb = Workbook()
    form = wb.active; form.title = 'Change Order'; build_form(form, None, 'Yes')
    ex = wb.create_sheet('Example'); build_form(ex, EXAMPLE, 'No')
    rm = wb.create_sheet('Read Me'); build_readme(rm)
    wb.active = 0
    wb.properties.creator = 'Hive10000'; wb.properties.lastModifiedBy = 'Hive10000'
    wb.properties.title = 'Change Order Form (free)'
    wb.properties.description = 'Free one-page change order form from Hive10000. https://hive10000.com/free-change-order-form-excel.html'
    wb.save(OUT); print('wrote', OUT)

if __name__ == '__main__':
    main()
