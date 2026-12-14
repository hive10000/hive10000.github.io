#!/usr/bin/env python3
"""Build the free one-page construction estimate: Construction_Estimate_Free.xlsx

Usage: python3 make_free_estimate.py [output.xlsx]
Needs openpyxl. Sheets: "Estimate" (blank form), "Example" (filled in, fictional data), "Read Me".
The form is one printed page (US Letter, portrait), columns A to F. Columns H and I do not print: they hold
the notes, a category for each line, totals by category and a margin check for the contractor's own use.
Input cells are unlocked; formula cells are locked. Input cells are tinted yellow by conditional formatting
while cell I4 is not "No". The form adds up prices the user types. It does not build a price from cost.
After any change here: rebuild, run test_free_estimate.py on the new file, and replace the file in downloads/
and its picture in assets/ together.
"""
import sys, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Protection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1] if len(sys.argv) > 1 else 'Construction_Estimate_Free.xlsx'
PRODUCT_URL = 'https://hive10000.com/estimate-bid-sheet-template.html'
GUIDE_URL = 'https://hive10000.com/guides/markup-vs-margin-on-a-bid.html'
PAGE_URL = 'https://hive10000.com/free-construction-estimate-template-excel.html'

NAVY = '12263F'; AMBER = 'B87A00'; GREY = '5B6472'; LINE = 'B8BEC8'; YELLOW = 'FFF4C2'
MONEY = '$#,##0.00;-$#,##0.00'; DATE = 'mm/dd/yyyy'; PCT = '0.0%'
thin = Side(style='thin', color=LINE); med = Side(style='medium', color=NAVY); dbl = Side(style='double', color=NAVY)
FIRST, LAST = 20, 35                      # 16 estimate lines
LINE_ROWS = range(FIRST, LAST + 1)
CATS = ['Materials', 'Labor', 'Equipment', 'Subcontractors', 'Permits', 'Other']
CAT_ROWS = range(38, 44)                  # totals by category, H38:I43
TERMS = ('This estimate covers only the work listed above. Work that is not listed is priced separately '
         'by written change order. The prices are good until the date shown at the top.')

# The filled-in example. Fictional job: the kitchen remodel of the guides, before the contract was signed.
# Each price is the estimated cost of guide 5 by category with a 25% markup on cost, so the six category totals
# are 1.25 times guide 5's original estimate and the total is the guide's $48,500.00 original contract.
EXAMPLE = dict(
    company='Example Remodeling Co. (fictional)', addr='100 Example Street, Tampa, FL 33602',
    contact='(813) 555-0100   office@example.com', lic='License # CBC-0000000 (sample)',
    no='EST-2026-014', date=datetime.date(2026, 8, 3), days=30,
    client='Pat and Jordan Sample', jobaddr='200 Sample Avenue, Tampa, FL 33602', job='Kitchen remodel', by='Sam Example, owner',
    scope='Remodel the kitchen in its present layout. Remove the old cabinets, countertops, sink and flooring. '
          'Install new cabinets, countertops, sink, faucet, disposal, range hood and flooring. Patch, prime and paint '
          'the walls and ceiling. Plumbing and electrical work by licensed subcontractors. Building permit included.',
    lines=[  # item, qty, unit, unit price, category
        ('Demolition and floor protection, labor', 28, 'hr', 72.50, 'Labor'),
        ('Framing, blocking and subfloor prep, labor', 22, 'hr', 72.50, 'Labor'),
        ('Cabinet and trim installation, labor', 64, 'hr', 72.50, 'Labor'),
        ('Flooring, paint and punch list, labor', 56, 'hr', 72.50, 'Labor'),
        ('Cabinets, delivered', None, 'lot', 9400.00, 'Materials'),
        ('Flooring and underlayment', 180, 'sq ft', 10.50, 'Materials'),
        ('Sink, faucet, disposal and range hood', None, 'lot', 3450.00, 'Materials'),
        ('Lumber, trim, hardware, paint and sundries', None, 'lot', 3010.00, 'Materials'),
        ('Plumbing, rough-in and finish', None, 'lot', 4375.00, 'Subcontractors'),
        ('Electrical, rough-in and finish', None, 'lot', 5000.00, 'Subcontractors'),
        ('Drywall, hang and finish', None, 'lot', 3750.00, 'Subcontractors'),
        ('Countertops: template, fabricate and install', None, 'lot', 3000.00, 'Subcontractors'),
        ('Dust control and demolition equipment rental', None, 'lot', 525.00, 'Equipment'),
        ('Building permit', None, 'lot', 800.00, 'Permits'),
        ('Dumpster, hauling and portable toilet', None, 'lot', 975.00, 'Other')],
    tax=None,
    excl='Appliances other than the range hood. Repair of hidden damage found after demolition. '
         'Changes to the layout of walls, windows, plumbing or gas lines.',
    pay='As set out in the written contract.',
    cost=38800.00)
# What the Example sheet must show after recalculation (checked by the test script, not used by the build).
EXAMPLE_EXPECTED = dict(
    F20=2030.00, F21=1595.00, F22=4640.00, F23=4060.00, F24=9400.00, F25=1890.00, F26=3450.00, F27=3010.00,
    F28=4375.00, F29=5000.00, F30=3750.00, F31=3000.00, F32=525.00, F33=800.00, F34=975.00,
    F36=48500.00, F38=48500.00,
    I38=17750.00, I39=12325.00, I40=525.00, I41=16125.00, I42=800.00, I43=975.00, I44=0.00,
    I48=9700.00, E10=datetime.date(2026, 9, 2))
EXAMPLE_EXPECTED_PCT = dict(I49=20.0, I50=25.0)

def build_form(ws, data=None, highlight='Yes'):
    d = data or {}
    inputs = []                                   # cell ranges that are the user's to fill in
    def put(ref, value=None, bold=False, size=10.5, color='000000', align='left', valign='center', fmt=None, wrap=False, indent=0):
        c = ws[ref]; c.value = value
        c.font = Font(name='Arial', size=size, bold=bold, color=color)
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

    for col, w in zip('ABCDEFGHI', (24, 23, 9, 9, 15, 17, 3, 46, 14)): ws.column_dimensions[col].width = w

    # header
    inp('A1:D1', d.get('company'), bold=True, size=17, color=NAVY); ws.row_dimensions[1].height = 27
    ws.merge_cells('E1:F1'); put('E1', 'ESTIMATE', bold=True, size=17, color=AMBER, align='right')
    inp('A2:D2', d.get('addr'), color=GREY); inp('A3:D3', d.get('contact'), color=GREY); inp('A4:D4', d.get('lic'), color=GREY)
    put('E2', 'Estimate no.', bold=True, align='right'); inp('F2', d.get('no'), align='right'); box('F2')
    put('E3', 'Date', bold=True, align='right'); inp('F3', d.get('date'), align='right', fmt=DATE); box('F3')
    put('E4', 'Good for (days)', bold=True, align='right'); inp('F4', d.get('days'), align='right', fmt='0'); box('F4')
    if not d:                                     # the blank form shows what goes in each header cell
        ws['A1'].value = 'Your Company Name'; ws['A2'].value = 'Street address, city, state, ZIP'
        ws['A3'].value = 'Phone and email'; ws['A4'].value = 'License number'
    # client and job
    section(6, 'Client and job')
    for r, label, key in ((7, 'Client', 'client'), (8, 'Job address', 'jobaddr'), (9, 'Job name', 'job')):
        put(f'A{r}', label, bold=True); inp(f'B{r}:F{r}', d.get(key)); box(f'B{r}:F{r}')
    put('A10', 'Prepared by', bold=True); inp('B10', d.get('by')); box('B10')
    ws.merge_cells('C10:D10'); put('C10', 'Good until', bold=True, align='right', indent=1)
    ws.merge_cells('E10:F10'); put('E10', '=IF(OR(F3="",F4=""),"",F3+F4)', bold=True, align='left', fmt=DATE, indent=1); box('E10:F10')
    # scope
    section(12, 'Scope of work')
    inp('A13:F16', d.get('scope'), wrap=True, valign='top'); box('A13:F16')
    for r in (13, 14, 15, 16): ws.row_dimensions[r].height = 17
    # lines
    section(18, 'Estimate')
    ws.merge_cells(f'A19:B19')
    for ref, text, al in (('A19', 'Item', 'left'), ('C19', 'Qty', 'right'), ('D19', '  Unit', 'left'), ('E19', 'Unit price', 'right'), ('F19', 'Amount', 'right')):
        put(ref, text, bold=True, size=10, color='FFFFFF', align=al)
    for col in 'ABCDEF': ws[f'{col}19'].fill = PatternFill('solid', start_color=NAVY, end_color=NAVY)
    put('H19', 'Category of each line (does not print)', bold=True, size=10, color='FFFFFF')
    ws['H19'].fill = PatternFill('solid', start_color=GREY, end_color=GREY)
    lines = d.get('lines', [])
    for i, r in enumerate(LINE_ROWS):
        item, qty, unit, price, cat = lines[i] if i < len(lines) else (None, None, None, None, None)
        inp(f'A{r}:B{r}', item); inp(f'C{r}', qty, align='right', fmt='#,##0.##'); inp(f'D{r}', unit, indent=1); inp(f'E{r}', price, align='right', fmt=MONEY)
        put(f'F{r}', f'=IF(E{r}="","",ROUND(IF(C{r}="",1,C{r})*E{r},2))', align='right', fmt=MONEY)
        box(f'A{r}:F{r}')
        inp(f'H{r}', cat); box(f'H{r}')
    put('E36', 'Subtotal', bold=True, align='right'); put('F36', f'=SUM(F{FIRST}:F{LAST})', align='right', fmt=MONEY); box('F36')
    ws.merge_cells('A37:E37'); put('A37', 'Sales tax, if any (type the amount)', bold=True, align='right')
    inp('F37', d.get('tax'), align='right', fmt=MONEY); box('F37')
    ws.merge_cells('A38:E38'); put('A38', 'Total estimate', bold=True, size=12, align='right')
    put('F38', '=ROUND(F36+N(F37),2)', bold=True, size=12, align='right', fmt=MONEY); ws['F38'].border = Border(left=thin, right=thin, top=thin, bottom=dbl)
    ws.row_dimensions[38].height = 20
    # not included, payment, terms
    section(40, 'Not included')
    inp('A41:F42', d.get('excl'), wrap=True, valign='top'); box('A41:F42')
    for r in (41, 42): ws.row_dimensions[r].height = 17
    put('A43', 'Payment terms', bold=True); inp('B43:F43', d.get('pay')); box('B43:F43')
    inp('A45:F46', TERMS, wrap=True, valign='top', size=9.5, color=GREY)
    for r in (45, 46): ws.row_dimensions[r].height = 15
    # signatures
    put('A48', 'Contractor', bold=True, color=NAVY); put('D48', 'Client, accepting this estimate', bold=True, color=NAVY)
    for r, label, h in ((49, 'Signature', 30), (51, 'Printed name and title', 22), (53, 'Date', 22)):
        ws.row_dimensions[r].height = h
        ws.merge_cells(f'A{r}:B{r}'); ws.merge_cells(f'D{r}:F{r}')
        for col in 'AB': ws[f'{col}{r}'].border = Border(bottom=Side(style='thin', color='000000'))
        for col in 'DEF': ws[f'{col}{r}'].border = Border(bottom=Side(style='thin', color='000000'))
        ws[f'A{r}'].alignment = Alignment(vertical='bottom'); ws[f'D{r}'].alignment = Alignment(vertical='bottom')
        if r != 49:                               # printed name and date can be typed; the signature is by hand
            for rng in (f'A{r}:B{r}', f'D{r}:F{r}'):
                for row in ws[rng]:
                    for cell in row: cell.protection = Protection(locked=False)
                ws[rng.split(':')[0]].font = Font(name='Arial', size=10.5)
                inputs.append(rng)
        put(f'A{r+1}', label, size=8.5, color=GREY); put(f'D{r+1}', label, size=8.5, color=GREY)
        ws.row_dimensions[r + 1].height = 12

    # side panel, outside the print area
    def side(r, text, bold=False, color='000000', size=10, link=None):
        c = put(f'H{r}', text, bold=bold, color=color, size=size, wrap=True, valign='top')
        if link: c.hyperlink = link; c.font = Font(name='Arial', size=size, bold=True, color='0B4F9E', underline='single')
        return c
    side(1, 'How to use this form', bold=True, color=NAVY, size=12)
    side(2, 'Fill in the yellow cells. The other numbers are formulas.')
    side(3, 'Columns H and I do not print.', color=GREY)
    side(4, 'Show yellow on input cells (Yes or No)', bold=True)
    t = put('I4', highlight, bold=True, align='center'); t.protection = Protection(locked=False)
    t.fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW); box('I4')
    side(5, 'Set it to No before you print or save a PDF.', color=GREY)
    side(7, 'Type the price the client pays on each line.')
    side(8, 'A line with a unit price and no quantity counts as 1.')
    side(9, 'Enter a credit or discount as a negative unit price.')
    side(10, 'Steps and notes are on the Read Me sheet.', color=GREY)
    side(12, 'Pricing from your costs?', bold=True, color=NAVY, size=12)
    side(13, 'This form adds up the prices you type. The Estimate & Bid Sheet builds the price from materials, labor with burden, equipment and subcontractor quotes, with your markup, overhead and profit.')
    ws['H13'].alignment = Alignment(wrap_text=True, vertical='top'); ws.merge_cells('H13:I16')
    side(17, 'See the Estimate & Bid Sheet at hive10000.com', link=PRODUCT_URL)
    # totals by category
    put('H37', 'Totals by category', bold=True, color=NAVY, size=12)
    for r, cat in zip(CAT_ROWS, CATS):
        put(f'H{r}', cat, size=10)
        put(f'I{r}', f'=SUMIF($H${FIRST}:$H${LAST},H{r},$F${FIRST}:$F${LAST})', align='right', fmt=MONEY, size=10); box(f'I{r}')
    put('H44', 'Lines with no category (should be $0.00)', size=10, color=GREY)
    put('I44', f'=ROUND(F36-SUM(I{CAT_ROWS[0]}:I{CAT_ROWS[-1]}),2)', align='right', fmt=MONEY, size=10); box('I44')
    # margin check
    put('H46', 'Check your margin before you send it', bold=True, color=NAVY, size=12)
    put('H47', 'Your estimated cost of this job', size=10); inp('I47', d.get('cost'), align='right', fmt=MONEY, size=10); box('I47')
    put('H48', 'Gross profit (subtotal minus your cost)', size=10)
    put('I48', '=IF(I47="","",ROUND(F36-I47,2))', align='right', fmt=MONEY, size=10); box('I48')
    put('H49', 'Gross margin (profit as a share of price)', size=10)
    put('I49', '=IF(OR(I47="",F36=0),"",(F36-I47)/F36)', align='right', fmt=PCT, size=10); box('I49')
    put('H50', 'Markup on cost (profit as a share of cost)', size=10)
    put('I50', '=IF(OR(I47="",I47=0),"",(F36-I47)/I47)', align='right', fmt=PCT, size=10); box('I50')
    put('H51', 'Sales tax is left out of all three.', size=10, color=GREY)

    # validation
    def dv(kind, rngs, **kw):
        v = DataValidation(type=kind, allow_blank=True, **kw); ws.add_data_validation(v)
        for r in rngs: v.add(r)
        return v
    dv('list', [f'H{FIRST}:H{LAST}'], formula1='"%s"' % ','.join(CATS), showErrorMessage=True, errorTitle='Category', error='Pick one of the six categories from the list, or leave the cell empty.')
    dv('list', ['I4'], formula1='"Yes,No"', showErrorMessage=True, errorTitle='Yes or No', error='Enter Yes or No.')
    num = dict(operator='between', formula1='-100000000', formula2='100000000', showErrorMessage=True, errorTitle='Number needed', error='Enter a number. Use a minus sign for a credit.')
    dv('decimal', [f'C{FIRST}:C{LAST}', f'E{FIRST}:E{LAST}', 'F37'], **num)
    dv('decimal', ['I47'], operator='between', formula1='0', formula2='100000000', showErrorMessage=True, errorTitle='Number needed', error='Enter your estimated cost as a number, 0 or more.')
    dv('whole', ['F4'], operator='between', formula1='0', formula2='3650', showErrorMessage=True, errorTitle='Days', error='Enter a whole number of days, for example 30.')
    dv('date', ['F3'], operator='greaterThan', formula1='36526', showErrorMessage=True, errorTitle='Date needed', error='Enter a date, for example 8/3/2026.')

    # yellow tint on input cells while I4 is not "No"
    fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW, bgColor=YELLOW)
    for rng in inputs:
        ws.conditional_formatting.add(rng, FormulaRule(formula=['$I$4<>"No"'], fill=fill))

    # page setup and protection
    ws.print_area = 'A1:F54'
    ws.page_setup.orientation = 'portrait'; ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.55; ws.page_margins.top = 0.55; ws.page_margins.bottom = 0.55
    ws.page_margins.header = ws.page_margins.footer = 0.3
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False
    ws.protection.sheet = True; ws.protection.formatColumns = False; ws.protection.formatRows = False
    return inputs

def build_readme(ws):
    ws.column_dimensions['A'].width = 112; ws.sheet_view.showGridLines = False
    rows = [
        ('Construction Estimate Template (free)', 'h1'),
        ('A one-page estimate from Hive10000. Fill it in, print it or save it as a PDF, and send it to your client.', 'p'),
        ('', 'p'),
        ('How to use it', 'h2'),
        ('1. Open the Estimate sheet. Yellow cells are yours to fill in. The other numbers are formulas.', 'p'),
        ('2. Enter your company details once at the top, then save a copy of the file as your own blank estimate.', 'p'),
        ('3. Give each estimate its own number and date. Enter how many days the prices are good for; the form shows the last day.', 'p'),
        ('4. Write the scope of work so that someone who was not at the walk-through understands what is included.', 'p'),
        ('5. List the lines. Type the price the client pays. Quantity times unit price gives the amount.', 'p'),
        ('   A line with a unit price and no quantity counts as 1. Enter a credit or discount as a negative unit price.', 'p'),
        ('6. If sales tax applies to the job, type the amount on the sales tax line. The form does not work it out.', 'p'),
        ('7. Under Not included, list what the price leaves out. Enter the payment terms.', 'p'),
        ('8. In cell I4 choose No to turn off the yellow, then print or save as a PDF. The form prints on one US Letter page.', 'p'),
        ('', 'p'),
        ('The two columns that do not print', 'h2'),
        ('Columns H and I are for you, not for the client. Nothing in them prints.', 'p'),
        ('Category: pick Materials, Labor, Equipment, Subcontractors, Permits or Other beside each line. The form totals the estimate by category.', 'p'),
        ('Check your margin: type what you expect the job to cost you. The form shows gross profit, gross margin and markup on cost.', 'p'),
        ('Leave both empty if you do not need them. The estimate adds up the same either way.', 'p'),
        ('', 'p'),
        ('What the formulas do', 'h2'),
        ('Amount = quantity x unit price, rounded to the cent.', 'p'),
        ('Subtotal = the sum of the amounts.', 'p'),
        ('Total estimate = subtotal + the sales tax amount you typed.', 'p'),
        ('Good until = the date of the estimate + the number of days it is good for.', 'p'),
        ('Total for a category = the sum of the amounts on the lines marked with that category.', 'p'),
        ('Gross profit = subtotal - your estimated cost.', 'p'),
        ('Gross margin = gross profit / subtotal. Markup on cost = gross profit / your estimated cost.', 'p'),
        ('', 'p'),
        ('Things to know', 'h2'),
        ('The Example sheet shows the form filled in. The company, client, job and amounts on it are fictional.', 'p'),
        ('This form adds up the prices you type. It does not work out your costs, labor burden, overhead or profit.', 'p'),
        ('It is an estimate form. It is not a contract form, and it does not contain wording that your state may require in a contract.', 'p'),
        ('The sentence above the signatures is a starting point. Edit it to match how you do business.', 'p'),
        ('The sheets are protected with no password so a stray keystroke cannot break a formula.', 'p'),
        ('To change the layout in Excel, choose Review, then Unprotect Sheet.', 'p'),
        ('', 'p'),
        ('When you need to build the price', 'h2'),
        ('The Hive10000 Estimate & Bid Sheet is a separate paid Excel workbook. It has Materials, Labor, Equipment and Subs sheets,', 'p'),
        ('labor burden, overhead and profit percentages, a Summary sheet with gross margin, and a one-page client estimate.', 'p'),
        ('See the Estimate & Bid Sheet', 'link', PRODUCT_URL),
        ('Guide: markup versus margin on a bid, with the two formulas side by side', 'link', GUIDE_URL),
        ('Where this free template came from', 'link', PAGE_URL),
        ('', 'p'),
        ('License and notices', 'h2'),
        ('Free to use and change inside your own business, on any number of jobs. Do not resell or republish the file.', 'p'),
        ('Built with the assistance of AI tools and reviewed for formula accuracy. Sample data is fictional.', 'p'),
        ('Not accounting, legal or tax advice. This form does not tell you what your state requires for estimates, contracts,', 'p'),
        ('deposits or sales tax. Ask your state licensing board or a construction attorney what applies to your work.', 'p'),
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
    form = wb.active; form.title = 'Estimate'; build_form(form, None, 'Yes')
    ex = wb.create_sheet('Example'); build_form(ex, EXAMPLE, 'No')
    rm = wb.create_sheet('Read Me'); build_readme(rm)
    wb.active = 0
    wb.properties.creator = 'Hive10000'; wb.properties.lastModifiedBy = 'Hive10000'
    wb.properties.title = 'Construction Estimate Template (free)'
    wb.properties.description = 'Free one-page construction estimate template from Hive10000. ' + PAGE_URL
    wb.save(OUT); print('wrote', OUT)

if __name__ == '__main__':
    main()
