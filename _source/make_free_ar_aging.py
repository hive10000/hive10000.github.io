#!/usr/bin/env python3
"""Build the free one-page AR aging report: AR_Aging_Report_Free.xlsx

Usage: python3 make_free_ar_aging.py [output.xlsx]
Needs openpyxl. Sheets: "Aging Report" (blank), "Example" (filled in, fictional data), "Read Me".
The report is one printed page (US Letter, landscape), columns A to P: 20 open invoices, one as-of date.
Columns R to U do not print: R holds a call note for each invoice, T and U hold the notes on how to use the
sheet, the Yes or No cell for the yellow tint, a check cell and the link to the paid workbook.
Input cells are unlocked; formula cells are locked. Input cells are tinted yellow by conditional formatting
while cell U4 is not "No". Days past due are counted from the due date. Retainage held is taken out of the
balance before it is aged, the way guides 7 and 8 on the site do it.
After any change here: rebuild, run test_free_ar_aging.py on the new file, and replace the file in downloads/
and its picture in assets/ together.
"""
import sys, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Protection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1] if len(sys.argv) > 1 else 'AR_Aging_Report_Free.xlsx'
PRODUCT_URL = 'https://hive10000.com/invoice-payment-tracker-template.html'
GUIDE_URL = 'https://hive10000.com/guides/ar-aging-report-for-subcontractors.html'
PAGE_URL = 'https://hive10000.com/free-ar-aging-report-template-excel.html'

NAVY = '12263F'; AMBER = 'B87A00'; GREY = '5B6472'; LINE = 'B8BEC8'; YELLOW = 'FFF4C2'; SHADE = 'EEF1F5'
MONEY = '$#,##0.00;-$#,##0.00'; DATE = 'mm/dd/yyyy'; PCT = '0.0%'
thin = Side(style='thin', color=LINE); med = Side(style='medium', color=NAVY); dbl = Side(style='double', color=NAVY)
FIRST, LAST = 6, 25                       # 20 invoice lines
LINE_ROWS = range(FIRST, LAST + 1)
TOT = 26                                  # totals row
ASOF = 'O2'                               # the as-of date
TOGGLE = 'U4'                             # Yes or No: yellow tint on input cells
CHECK = 'U13'                             # balances not in a bucket
BUCKETS = ['Current', '1-30', '31-60', '61-90', '90+']
BUCKET_COLS = 'LMNOP'
NOTE = ('Balance = gross amount - retainage held - payments received. Days past due = as-of date - due date; '
        'an invoice that is not due yet shows 0 and sits under Current. Retainage held is owed to you but is not '
        'yet due, so it stays out of the five columns until you bill it.')

# The filled-in example. Fictional: the electrical subcontractor and the eight open invoices of guide 7
# (AR aging for a subcontractor), aged as of Monday, November 30, 2026. No number differs from the guide.
EXAMPLE = dict(
    company='Example Electric Co. (fictional)', asof=datetime.date(2026, 11, 30),
    lines=[  # invoice no., client, invoice date, terms in days, gross amount, retainage, payments received, call note
        ('1041', 'Builder A', datetime.date(2026, 7, 20), 30, 12400.00, 0.10, 5000.00, 'Ask what the partial payment covered and what is holding the rest.'),
        ('1048', 'Builder B', datetime.date(2026, 8, 14), 30, 3850.00, None, None, 'Last day of work Aug 12. Check the notice and lien dates first.'),
        ('1052', 'Builder A', datetime.date(2026, 9, 8), 30, 9600.00, 0.10, None, 'Same call as 1041.'),
        ('1055', 'Builder C', datetime.date(2026, 9, 25), 45, 18200.00, 0.05, None, 'Confirm it is approved and get a payment date.'),
        ('1058', 'Owner D', datetime.date(2026, 10, 6), 15, 1275.00, None, None, 'One call.'),
        ('1061', 'Builder B', datetime.date(2026, 10, 19), 30, 6300.00, None, 2000.00, 'Same call as 1048.'),
        ('1064', 'Builder C', datetime.date(2026, 11, 6), 45, 14750.00, 0.05, None, None),
        ('1067', 'Builder A', datetime.date(2026, 11, 16), 30, 7900.00, 0.10, None, None)])
# What the Example sheet must show after recalculation (checked by the test script, not used by the build).
# Per line: due date, retainage held, balance, days past due, bucket column.
EXAMPLE_LINES_EXPECTED = [
    (datetime.date(2026, 8, 19), 1240.00, 6160.00, 103, 'P'),
    (datetime.date(2026, 9, 13), 0.00, 3850.00, 78, 'O'),
    (datetime.date(2026, 10, 8), 960.00, 8640.00, 53, 'N'),
    (datetime.date(2026, 11, 9), 910.00, 17290.00, 21, 'M'),
    (datetime.date(2026, 10, 21), 0.00, 1275.00, 40, 'N'),
    (datetime.date(2026, 11, 18), 0.00, 4300.00, 12, 'M'),
    (datetime.date(2026, 12, 21), 737.50, 14012.50, 0, 'L'),
    (datetime.date(2026, 12, 16), 790.00, 7110.00, 0, 'L')]
EXAMPLE_EXPECTED = dict(
    E26=74275.00, G26=7000.00, I26=4637.50, J26=62637.50,
    L26=21122.50, M26=21590.00, N26=9915.00, O26=3850.00, P26=6160.00,
    E29=62637.50, E30=41515.00, E31=10010.00, E32=4637.50, U13=0.00)
EXAMPLE_EXPECTED_PCT = dict(F30=66.3, F31=16.0)

def build_report(ws, data=None, highlight='Yes'):
    d = data or {}
    inputs = []                                   # cell ranges that are the user's to fill in
    def put(ref, value=None, bold=False, size=10, color='000000', align='left', valign='center', fmt=None, wrap=False, indent=0):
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
    def shade(rng, color):
        for row in (ws[rng] if ':' in rng else ((ws[rng],),)):
            for cell in row: cell.fill = PatternFill('solid', start_color=color, end_color=color)

    widths = dict(A=10, B=20, C=11.5, D=7.5, E=13.5, F=9.5, G=13.5, H=11.5, I=12.5, J=13.5, K=9.5,
                  L=12.5, M=12.5, N=12.5, O=12.5, P=12.5, Q=3, R=58, S=3, T=64, U=13)
    for col, w in widths.items(): ws.column_dimensions[col].width = w

    # header
    inp('A1:H1', d.get('company'), bold=True, size=16, color=NAVY); ws.row_dimensions[1].height = 26
    if not d: ws['A1'].value = 'Your Company Name'
    ws.merge_cells('K1:P1'); put('K1', 'AR AGING REPORT', bold=True, size=16, color=AMBER, align='right')
    ws.merge_cells('A2:H2'); put('A2', 'Open invoices by days past due, counted from the due date', color=GREY)
    ws.merge_cells('M2:N2'); put('M2', 'As of', bold=True, size=11, align='right', indent=1)
    inp('O2:P2', d.get('asof'), bold=True, size=11, align='left', fmt=DATE, indent=1); box('O2:P2'); ws.row_dimensions[2].height = 19
    # group headings
    for rng, text in (('A4:G4', 'You enter'), ('H4:K4', 'Worked out for each invoice'), ('L4:P4', 'Balance by days past due')):
        ws.merge_cells(rng); put(rng.split(':')[0], text, bold=True, size=9.5, color=NAVY, align='center')
        for row in ws[rng]:
            for cell in row: cell.border = Border(bottom=med)
    heads = ['Invoice no.', 'Client', 'Invoice date', 'Terms, days', 'Gross amount', 'Retainage %', 'Payments received',
             'Due date', 'Retainage held', 'Balance', 'Days past due'] + BUCKETS
    for col, text in zip('ABCDEFGHIJKLMNOP', heads):
        put(f'{col}5', text, bold=True, size=9.5, color='FFFFFF', align='left' if col in 'AB' else 'right', wrap=True)
    shade('A5:P5', NAVY); ws.row_dimensions[5].height = 30
    put('R5', 'Call notes for each invoice: who you spoke to, what is holding it, the promised date (does not print)', bold=True, size=9.5, color='FFFFFF', wrap=True)
    shade('R5', GREY)
    lines = d.get('lines', [])
    for i, r in enumerate(LINE_ROWS):
        no, client, date, terms, gross, ret, paid, note = lines[i] if i < len(lines) else (None,) * 8
        inp(f'A{r}', no); inp(f'B{r}', client); inp(f'C{r}', date, align='right', fmt=DATE); inp(f'D{r}', terms, align='right', fmt='0')
        inp(f'E{r}', gross, align='right', fmt=MONEY); inp(f'F{r}', ret, align='right', fmt=PCT); inp(f'G{r}', paid, align='right', fmt=MONEY)
        put(f'H{r}', f'=IF(C{r}="","",INT(C{r})+N(D{r}))', align='right', fmt=DATE)
        put(f'I{r}', f'=IF(E{r}="","",ROUND(E{r}*N(F{r}),2))', align='right', fmt=MONEY)
        put(f'J{r}', f'=IF(E{r}="","",ROUND(E{r}-I{r}-N(G{r}),2))', align='right', fmt=MONEY)
        put(f'K{r}', f'=IF(OR(${ASOF[0]}${ASOF[1]}="",C{r}="",E{r}=""),"",IF(J{r}=0,"",MAX(0,INT(${ASOF[0]}${ASOF[1]})-H{r})))', align='right', fmt='0')
        put(f'L{r}', f'=IF(K{r}="","",IF(K{r}=0,J{r},""))', align='right', fmt=MONEY)
        put(f'M{r}', f'=IF(K{r}="","",IF(AND(K{r}>=1,K{r}<=30),J{r},""))', align='right', fmt=MONEY)
        put(f'N{r}', f'=IF(K{r}="","",IF(AND(K{r}>=31,K{r}<=60),J{r},""))', align='right', fmt=MONEY)
        put(f'O{r}', f'=IF(K{r}="","",IF(AND(K{r}>=61,K{r}<=90),J{r},""))', align='right', fmt=MONEY)
        put(f'P{r}', f'=IF(K{r}="","",IF(K{r}>=91,J{r},""))', align='right', fmt=MONEY)
        box(f'A{r}:P{r}'); shade(f'H{r}:K{r}', SHADE); ws.row_dimensions[r].height = 20
        inp(f'R{r}', note, size=9.5); box(f'R{r}')
    # totals
    ws.merge_cells(f'A{TOT}:D{TOT}'); put(f'A{TOT}', 'Totals', bold=True, align='right', indent=1)
    for col in 'EGIJ' + BUCKET_COLS:
        put(f'{col}{TOT}', f'=SUM({col}{FIRST}:{col}{LAST})', bold=True, align='right', fmt=MONEY)
    for col in 'ABCDEFGHIJKLMNOP': ws[f'{col}{TOT}'].border = Border(top=med, bottom=dbl)
    ws.row_dimensions[TOT].height = 22
    # summary
    ws.merge_cells('A28:G28'); put('A28', 'Summary', bold=True, size=11.5, color=NAVY)
    for col in 'ABCDEFG': ws[f'{col}28'].border = Border(bottom=med)
    for r, label in ((29, 'Total open'), (30, 'Past due, 1 day or more'), (31, 'More than 60 days past due'), (32, 'Retainage held: owed, not yet due, in no column')):
        ws.merge_cells(f'A{r}:D{r}'); put(f'A{r}', label, bold=(r == 29)); ws.row_dimensions[r].height = 19
    put('E29', f'=J{TOT}', bold=True, align='right', fmt=MONEY); box('E29')
    put('E30', f'=SUM(M{TOT}:P{TOT})', align='right', fmt=MONEY); box('E30')
    put('F30', f'=IF(J{TOT}=0,"",E30/J{TOT})', align='right', fmt=PCT); put('G30', 'of total open', color=GREY, indent=1)
    put('E31', f'=O{TOT}+P{TOT}', align='right', fmt=MONEY); box('E31')
    put('F31', f'=IF(J{TOT}=0,"",E31/J{TOT})', align='right', fmt=PCT); put('G31', 'of total open', color=GREY, indent=1)
    put('E32', f'=I{TOT}', align='right', fmt=MONEY); box('E32')
    ws.merge_cells('I29:P32'); put('I29', NOTE, size=10, color=GREY, wrap=True, valign='top')

    # side panel, outside the print area
    def side(r, text, bold=False, color='000000', size=10, link=None):
        c = put(f'T{r}', text, bold=bold, color=color, size=size, wrap=True, valign='top')
        if link: c.hyperlink = link; c.font = Font(name='Arial', size=size, bold=True, color='0B4F9E', underline='single')
        return c
    side(1, 'How to use this report', bold=True, color=NAVY, size=12)
    side(2, 'Fill in the yellow cells. The other numbers are formulas.')
    side(3, 'Columns R to U do not print.', color=GREY)
    side(4, 'Show yellow on input cells (Yes or No)', bold=True)
    t = put(TOGGLE, highlight, bold=True, align='center'); t.protection = Protection(locked=False)
    t.fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW); box(TOGGLE)
    side(5, 'Set it to No before you print or save a PDF.', color=GREY)
    side(6, 'Type the as-of date in cell O2. Nothing is aged until you do.')
    side(7, 'List the invoices that are still open, one on each line.')
    side(8, 'An invoice with no terms is due on its invoice date.')
    side(9, 'Type retainage as a percent, for example 10%.')
    side(10, 'An invoice paid in full shows no days and sits in no column.')
    side(11, 'Steps and notes are on the Read Me sheet.', color=GREY)
    side(13, 'Balances not in a column (should be $0.00)')
    put(CHECK, f'=ROUND(J{TOT}-SUM(L{TOT}:P{TOT}),2)', align='right', fmt=MONEY); box(CHECK)
    side(15, 'More than 20 open invoices?', bold=True, color=NAVY, size=12)
    side(16, 'This report holds 20 invoices and one as-of date that you type. The Invoice & Payment Tracker is a 100-row invoice register with filters, an AR Summary by bucket and by client, and a lien-notice reminder with a day count you set.')
    ws.merge_cells('T16:U20')
    side(21, 'See the Invoice & Payment Tracker at hive10000.com', link=PRODUCT_URL)

    # validation
    def dv(kind, rngs, **kw):
        v = DataValidation(type=kind, allow_blank=True, **kw); ws.add_data_validation(v)
        for r in rngs: v.add(r)
        return v
    dv('list', [TOGGLE], formula1='"Yes,No"', showErrorMessage=True, errorTitle='Yes or No', error='Enter Yes or No.')
    dv('date', ['O2', f'C{FIRST}:C{LAST}'], operator='greaterThan', formula1='36526', showErrorMessage=True, errorTitle='Date needed', error='Enter a date, for example 11/30/2026.')
    dv('whole', [f'D{FIRST}:D{LAST}'], operator='between', formula1='0', formula2='3650', showErrorMessage=True, errorTitle='Days', error='Enter the payment terms as a whole number of days, for example 30.')
    dv('decimal', [f'E{FIRST}:E{LAST}', f'G{FIRST}:G{LAST}'], operator='between', formula1='-100000000', formula2='100000000', showErrorMessage=True, errorTitle='Number needed', error='Enter an amount. Use a minus sign for a credit.')
    dv('decimal', [f'F{FIRST}:F{LAST}'], operator='between', formula1='0', formula2='1', showErrorMessage=True, errorTitle='Percent needed', error='Enter the retainage as a percent from 0% to 100%, for example 10%.')

    # yellow tint on input cells while the toggle is not "No"
    fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW, bgColor=YELLOW)
    for rng in inputs:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${TOGGLE[0]}${TOGGLE[1]}<>"No"'], fill=fill))

    # page setup and protection
    ws.print_area = 'A1:P32'
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.5; ws.page_margins.top = 0.55; ws.page_margins.bottom = 0.55
    ws.page_margins.header = ws.page_margins.footer = 0.3
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = 'A6'
    ws.protection.sheet = True; ws.protection.formatColumns = False; ws.protection.formatRows = False
    return inputs

def build_readme(ws):
    ws.column_dimensions['A'].width = 118; ws.sheet_view.showGridLines = False
    rows = [
        ('AR Aging Report Template (free)', 'h1'),
        ('A one-page accounts receivable aging report from Hive10000: 20 open invoices, aged as of a date you type.', 'p'),
        ('', 'p'),
        ('How to use it', 'h2'),
        ('1. Open the Aging Report sheet. Yellow cells are yours to fill in. The other numbers are formulas.', 'p'),
        ('2. Type your company name once at the top, then save a copy of the file as your own blank report.', 'p'),
        ('3. Type the as-of date in cell O2. It is the day the report is run for. Nothing is aged until it is filled in.', 'p'),
        ('4. List each invoice that is still open: number, client, invoice date, payment terms in days and gross amount.', 'p'),
        ('   An invoice with no terms is due on its invoice date.', 'p'),
        ('5. If the client holds retainage on the invoice, type the percent, for example 10%. Leave it empty if there is none.', 'p'),
        ('6. Type the total of the payments received against the invoice so far.', 'p'),
        ('7. Read the report: each balance sits in one of five columns, and the Summary shows what is past due.', 'p'),
        ('8. In column R, which does not print, note who you spoke to, what is holding the payment and the date they promised.', 'p'),
        ('9. In cell U4 choose No to turn off the yellow, then print or save as a PDF. The report prints on one US Letter page, landscape.', 'p'),
        ('10. For next week or next month, save the file under a new name, change the as-of date and update the payments.', 'p'),
        ('', 'p'),
        ('What the formulas do', 'h2'),
        ('Due date = invoice date + terms in days.', 'p'),
        ('Retainage held = gross amount x retainage percent, rounded to the cent.', 'p'),
        ('Balance = gross amount - retainage held - payments received.', 'p'),
        ('Days past due = as-of date - due date. An invoice that is not due yet, or is due on the as-of date, shows 0.', 'p'),
        ('Current = the balance when days past due is 0. 1-30, 31-60 and 61-90 = the balance when the days fall in that range.', 'p'),
        ('90+ = the balance when days past due is 91 or more.', 'p'),
        ('Past due = the total of the four columns from 1-30 to 90+. More than 60 days past due = the total of 61-90 and 90+.', 'p'),
        ('Each share = that amount divided by total open.', 'p'),
        ('', 'p'),
        ('Things to know', 'h2'),
        ('The Example sheet shows the report filled in. The company, clients, invoices and amounts on it are fictional.', 'p'),
        ('Days are counted from the due date, not from the invoice date. Counting from the invoice date would add the payment', 'p'),
        ('terms to the days shown for every invoice.', 'p'),
        ('Retainage held is taken out of the balance before it is aged. It is totaled on its own line and sits in none of the', 'p'),
        ('five columns. When the contract makes it due, bill it and list that bill as its own invoice.', 'p'),
        ('An invoice paid in full has a balance of $0.00, shows no days past due and sits in no column. Take it off the report.', 'p'),
        ('An overpaid invoice shows a negative balance in its column. Enter a credit as a negative gross amount.', 'p'),
        ('The report does not know when the work on a job ended, so it shows no lien or notice deadline. Keep the last day of', 'p'),
        ('work for each job with its invoices, and ask a construction attorney in your state which dates apply to your work.', 'p'),
        ('The cell beside "Balances not in a column" should read $0.00. If it does not, the as-of date or an invoice date is missing.', 'p'),
        ('The sheets are protected with no password so a stray keystroke cannot break a formula.', 'p'),
        ('To change the layout in Excel, choose Review, then Unprotect Sheet.', 'p'),
        ('', 'p'),
        ('When one page is not enough', 'h2'),
        ('The Hive10000 Invoice & Payment Tracker is a separate paid Excel workbook. It is a 100-row invoice register with filters,', 'p'),
        ('an as-of date that follows today or can be frozen for month-end, an AR Summary by bucket and by client, and a', 'p'),
        ('lien-notice reminder with a day count you set.', 'p'),
        ('See the Invoice & Payment Tracker', 'link', PRODUCT_URL),
        ('Guide: AR aging for a subcontractor, with this example worked through and a call list', 'link', GUIDE_URL),
        ('Where this free template came from', 'link', PAGE_URL),
        ('', 'p'),
        ('License and notices', 'h2'),
        ('Free to use and change inside your own business, on any number of jobs. Do not resell or republish the file.', 'p'),
        ('Built with the assistance of AI tools and reviewed for formula accuracy. Sample data is fictional.', 'p'),
        ('Not accounting, legal or tax advice. This report does not tell you when a payment is legally due or when a lien', 'p'),
        ('or notice deadline falls. Ask your accountant or a construction attorney in your state.', 'p'),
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
    rep = wb.active; rep.title = 'Aging Report'; build_report(rep, None, 'Yes')
    ex = wb.create_sheet('Example'); build_report(ex, EXAMPLE, 'No')
    rm = wb.create_sheet('Read Me'); build_readme(rm)
    wb.active = 0
    wb.properties.creator = 'Hive10000'; wb.properties.lastModifiedBy = 'Hive10000'
    wb.properties.title = 'AR Aging Report Template (free)'
    wb.properties.description = 'Free one-page accounts receivable aging report template from Hive10000. ' + PAGE_URL
    wb.save(OUT); print('wrote', OUT)

if __name__ == '__main__':
    main()
