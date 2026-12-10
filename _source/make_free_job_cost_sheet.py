#!/usr/bin/env python3
"""Build the free one-job cost sheet: Job_Cost_Sheet_Free.xlsx

Usage: python3 make_free_job_cost_sheet.py [output.xlsx]
Needs openpyxl. Sheets: "Job Cost Sheet" (blank summary), "Cost Log" (blank, 50 lines), "Example" and "Example Log"
(filled in, fictional data), "Read Me".
The summary compares estimated cost with actual cost for one job in six categories. Actual cost is added up from the
cost log on the next sheet by category. Input cells are unlocked; formula cells are locked. Input cells are tinted
yellow by conditional formatting while the Yes/No cell beside each sheet is not "No", so the tint can be switched off
before printing. Each sheet prints on one US Letter page.
After any change here: rebuild, run test_free_job_cost_sheet.py, and copy the file to downloads/ in the repo.
"""
import sys, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Protection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1] if len(sys.argv) > 1 else 'Job_Cost_Sheet_Free.xlsx'
PRODUCT_URL = 'https://hive10000.com/job-costing-tracker-template.html'
GUIDE_URL = 'https://hive10000.com/guides/estimate-vs-actual-job-costing.html'
PAGE_URL = 'https://hive10000.com/free-job-cost-sheet-excel.html'

NAVY = '12263F'; AMBER = 'B87A00'; GREY = '5B6472'; LINE = 'B8BEC8'; YELLOW = 'FFF4C2'
MONEY = '$#,##0.00;-$#,##0.00'; MONEYV = '$#,##0.00;[Red]-$#,##0.00'; DATE = 'mm/dd/yyyy'
PCT = '0.0%'; PCTV = '0.0%;[Red]-0.0%'; HRS = '#,##0.##'; HRSV = '#,##0.##;[Red]-#,##0.##'
thin = Side(style='thin', color=LINE); med = Side(style='medium', color=NAVY); dbl = Side(style='double', color=NAVY)
CATS = ['Materials', 'Labor', 'Equipment', 'Subcontractors', 'Permits', 'Other']
CAT_ROWS = range(13, 19)           # six category rows on the summary
TOTAL_ROW = 19; HOURS_ROW = 21; CHECK_ROW = 22
LOG_FIRST, LOG_LAST = 5, 54        # 50 cost log lines

# The filled-in example. Fictional job: the kitchen remodel from the guide at GUIDE_URL, at the end of the job.
d8 = datetime.date
EXAMPLE = dict(
    company='Example Remodeling Co. (fictional)', addr='100 Example Street, Tampa, FL 33602',
    contact='(813) 555-0100   office@example.com', jobno='2026-014', through=d8(2026, 10, 16),
    job='Kitchen remodel', client='Pat and Jordan Sample', jobaddr='200 Sample Avenue, Tampa, FL 33602',
    cdate=d8(2026, 8, 17),
    est={'Materials': 14200.00, 'Labor': 9860.00, 'Equipment': 420.00, 'Subcontractors': 12900.00, 'Permits': 640.00, 'Other': 780.00},
    co={'Materials': -56.00, 'Labor': 464.00, 'Equipment': None, 'Subcontractors': 944.00, 'Permits': None, 'Other': 40.00},
    est_hours=170, co_hours=8, contract=48500.00, co_price=1740.00,
    notes='Labor ran 18 hours past a 178-hour budget and is $1,044.00 of the $1,520.00 overrun. Materials ran $446.00 over. '
          'Subcontractors and permits came in on the number. Allow more hours on the next kitchen.',
    log=[  # date, vendor or employee, description, category, hours, amount
        (d8(2026, 9, 3), 'City building department', 'Building permit', 'Permits', None, 640.00),
        (d8(2026, 9, 8), 'Lumber yard', 'Framing lumber, blocking and fasteners', 'Materials', None, 512.00),
        (d8(2026, 9, 8), 'Waste hauler', 'Dumpster, delivery and first pull', 'Other', None, 285.00),
        (d8(2026, 9, 11), 'Crew timecards', 'Week ending Sep 11', 'Labor', 32, 1856.00),
        (d8(2026, 9, 14), 'Rental yard', 'Dust control and demo equipment, one week', 'Equipment', None, 365.00),
        (d8(2026, 9, 16), 'Lumber yard', 'Plywood, joist lumber, adhesive (CO 002)', 'Materials', None, 258.00),
        (d8(2026, 9, 16), 'Transfer station', 'Dump fee, rotted subfloor (CO 002)', 'Other', None, 40.00),
        (d8(2026, 9, 18), 'Crew timecards', 'Week ending Sep 18', 'Labor', 40, 2320.00),
        (d8(2026, 9, 18), 'Plumber', 'Rough-in', 'Subcontractors', None, 2150.00),
        (d8(2026, 9, 21), 'Cabinet supplier', 'Cabinets, delivered', 'Materials', None, 7642.00),
        (d8(2026, 9, 23), 'Flooring supplier', 'Flooring and underlayment', 'Materials', None, 1500.00),
        (d8(2026, 9, 25), 'Crew timecards', 'Week ending Sep 25', 'Labor', 36, 2088.00),
        (d8(2026, 9, 25), 'Drywall subcontractor', 'Hang and finish', 'Subcontractors', None, 3000.00),
        (d8(2026, 9, 25), 'Sanitation service', 'Portable toilet, weeks 1 to 3', 'Other', None, 180.00),
        (d8(2026, 9, 30), 'Electrician', 'Rough-in', 'Subcontractors', None, 2900.00),
        (d8(2026, 9, 30), 'Plumbing supply', 'Sink, faucet and disposal', 'Materials', None, 1186.00),
        (d8(2026, 10, 2), 'Crew timecards', 'Week ending Oct 2', 'Labor', 32, 1856.00),
        (d8(2026, 10, 5), 'Lumber yard', 'Trim, casing and toe kick', 'Materials', None, 648.00),
        (d8(2026, 10, 6), 'Appliance supplier', 'Range hood and duct', 'Materials', None, 1620.00),
        (d8(2026, 10, 7), 'Paint store', 'Primer, paint and sundries', 'Materials', None, 412.00),
        (d8(2026, 10, 8), 'Countertop fabricator', 'Template, fabricate and install', 'Subcontractors', None, 2400.00),
        (d8(2026, 10, 9), 'Crew timecards', 'Week ending Oct 9', 'Labor', 32, 1856.00),
        (d8(2026, 10, 9), 'Hardware supplier', 'Cabinet pulls and hinges', 'Materials', None, 524.00),
        (d8(2026, 10, 9), 'Waste hauler', 'Dumpster, second pull', 'Other', None, 220.00),
        (d8(2026, 10, 13), 'Electrician', 'Finish, with CO 001 lights', 'Subcontractors', None, 2044.00),
        (d8(2026, 10, 14), 'Plumber', 'Finish', 'Subcontractors', None, 1350.00),
        (d8(2026, 10, 14), 'Lumber yard', 'Shims, caulk and fasteners', 'Materials', None, 288.00),
        (d8(2026, 10, 16), 'Crew timecards', 'Week ending Oct 16', 'Labor', 24, 1392.00),
        (d8(2026, 10, 16), 'Sanitation service', 'Portable toilet, weeks 4 to 6', 'Other', None, 180.00),
    ])
# What the Example sheet must show after recalculation (checked by the test script, not used by the build).
EXAMPLE_EXPECTED = dict(
    D13=14144.00, D14=10324.00, D15=420.00, D16=13844.00, D17=640.00, D18=820.00,
    E13=14590.00, E14=11368.00, E15=365.00, E16=13844.00, E17=640.00, E18=905.00,
    F13=-446.00, F14=-1044.00, F15=55.00, F16=0.00, F17=0.00, F18=-85.00,
    B19=38800.00, C19=1392.00, D19=40192.00, E19=41712.00, F19=-1520.00,
    D21=178, E21=196, F21=-18, E22=41712.00, H22=0.00,
    D28=50240.00, E28=50240.00, D29=40192.00, E29=41712.00, D30=10048.00, E30=8528.00)
EXAMPLE_EXPECTED_PCT = dict(G13=-3.2, G14=-10.1, G15=13.1, G16=0.0, G17=0.0, G18=-10.4, G19=-3.8, G21=-10.1,
                            H13=103.2, H14=110.1, H15=86.9, H16=100.0, H17=100.0, H18=110.4, H19=103.8, D31=20.0, E31=17.0)

def _tools(ws, inputs):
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
    return put, inp, box

def _finish(ws, inputs, toggle, area, protect_sort=False):
    fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW, bgColor=YELLOW)
    for rng in inputs:
        ws.conditional_formatting.add(rng, FormulaRule(formula=['$%s$%s<>"No"' % (toggle[0], toggle[1:])], fill=fill))
    ws.print_area = area
    ws.page_setup.orientation = 'portrait'; ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.55; ws.page_margins.top = 0.55; ws.page_margins.bottom = 0.55
    ws.page_margins.header = ws.page_margins.footer = 0.3
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False
    ws.protection.sheet = True; ws.protection.formatColumns = False; ws.protection.formatRows = False
    if protect_sort: ws.protection.sort = False; ws.protection.autoFilter = False

def build_summary(ws, logname, data=None, highlight='Yes'):
    d = data or {}; inputs = []; put, inp, box = _tools(ws, inputs)
    L = "'%s'" % logname
    def section(row, text):
        ws.merge_cells(f'A{row}:H{row}')
        put(f'A{row}', text, bold=True, size=12, color=NAVY)
        for col in 'ABCDEFGH': ws[f'{col}{row}'].border = Border(bottom=med)
        ws.row_dimensions[row].height = 20
    for col, w in zip('ABCDEFGHIJK', (19, 14.5, 14.5, 14.5, 14.5, 14.5, 10, 10, 3, 46, 12)): ws.column_dimensions[col].width = w

    # header
    inp('A1:E1', d.get('company'), bold=True, size=17, color=NAVY); ws.row_dimensions[1].height = 27
    ws.merge_cells('F1:H1'); put('F1', 'JOB COST SHEET', bold=True, size=17, color=AMBER, align='right')
    inp('A2:E2', d.get('addr'), color=GREY); inp('A3:E3', d.get('contact'), color=GREY)
    ws.merge_cells('F2:G2'); put('F2', 'Job number', bold=True, align='right'); inp('H2', d.get('jobno'), align='right'); box('H2')
    ws.merge_cells('F3:G3'); put('F3', 'Costs entered through', bold=True, align='right'); inp('H3', d.get('through'), align='right', fmt=DATE); box('H3')
    if not d:
        ws['A1'].value = 'Your Company Name'; ws['A2'].value = 'Street address, city, state, ZIP'; ws['A3'].value = 'Phone and email'
    # job
    section(5, 'Job')
    for r, label, key in ((6, 'Job name', 'job'), (7, 'Client', 'client'), (8, 'Job address', 'jobaddr')):
        put(f'A{r}', label, bold=True); inp(f'B{r}:H{r}', d.get(key)); box(f'B{r}:H{r}')
    put('A9', 'Contract date', bold=True); inp('B9', d.get('cdate'), fmt=DATE, align='left'); box('B9')
    for r in (6, 7, 8, 9): ws.row_dimensions[r].height = 16
    # cost by category
    section(11, 'Cost by category (at cost, before markup)')
    heads = ('Category', 'Original\nestimate', 'Change orders\n(cost)', 'Revised\nestimate', 'Actual\ncost', 'Variance', 'Variance %', '% spent')
    for col, text in zip('ABCDEFGH', heads):
        c = put(f'{col}12', text, bold=True, size=9.5, color='FFFFFF', align='left' if col == 'A' else 'right', wrap=True)
        c.fill = PatternFill('solid', start_color=NAVY, end_color=NAVY)
    ws.row_dimensions[12].height = 30
    for r, cat in zip(CAT_ROWS, CATS):
        put(f'A{r}', cat, bold=True)
        inp(f'B{r}', d.get('est', {}).get(cat), align='right', fmt=MONEY)
        inp(f'C{r}', d.get('co', {}).get(cat), align='right', fmt=MONEY)
        put(f'D{r}', f'=ROUND(B{r}+C{r},2)', align='right', fmt=MONEY)
        put(f'E{r}', f'=ROUND(SUMIF({L}!$D${LOG_FIRST}:$D${LOG_LAST},A{r},{L}!$F${LOG_FIRST}:$F${LOG_LAST}),2)', align='right', fmt=MONEY)
        put(f'F{r}', f'=ROUND(D{r}-E{r},2)', align='right', fmt=MONEYV)
        put(f'G{r}', f'=IF(D{r}=0,"",F{r}/D{r})', align='right', fmt=PCTV)
        put(f'H{r}', f'=IF(D{r}=0,"",E{r}/D{r})', align='right', fmt=PCT)
        box(f'A{r}:H{r}')
    r = TOTAL_ROW; a, z = CAT_ROWS[0], CAT_ROWS[-1]
    put(f'A{r}', 'Total', bold=True)
    for col in 'BCDE': put(f'{col}{r}', f'=ROUND(SUM({col}{a}:{col}{z}),2)', bold=True, align='right', fmt=MONEY)
    put(f'F{r}', f'=ROUND(D{r}-E{r},2)', bold=True, align='right', fmt=MONEYV)
    put(f'G{r}', f'=IF(D{r}=0,"",F{r}/D{r})', bold=True, align='right', fmt=PCTV)
    put(f'H{r}', f'=IF(D{r}=0,"",E{r}/D{r})', bold=True, align='right', fmt=PCT)
    for col in 'ABCDEFGH': ws[f'{col}{r}'].border = Border(left=thin, right=thin, top=thin, bottom=dbl)
    ws.merge_cells('A20:H20'); put('A20', 'Variance = revised estimate - actual cost. A negative number is over the estimate.', size=9, color=GREY)
    r = HOURS_ROW
    put(f'A{r}', 'Labor hours', bold=True)
    inp(f'B{r}', d.get('est_hours'), align='right', fmt=HRS); inp(f'C{r}', d.get('co_hours'), align='right', fmt=HRS)
    put(f'D{r}', f'=B{r}+C{r}', align='right', fmt=HRS)
    put(f'E{r}', f'=SUMIF({L}!$D${LOG_FIRST}:$D${LOG_LAST},"Labor",{L}!$E${LOG_FIRST}:$E${LOG_LAST})', align='right', fmt=HRS)
    put(f'F{r}', f'=D{r}-E{r}', align='right', fmt=HRSV)
    put(f'G{r}', f'=IF(D{r}=0,"",F{r}/D{r})', align='right', fmt=PCTV)
    put(f'H{r}', f'=IF(D{r}=0,"",E{r}/D{r})', align='right', fmt=PCT)
    box(f'A{r}:H{r}')
    r = CHECK_ROW
    ws.merge_cells(f'A{r}:D{r}'); put(f'A{r}', 'Total of the cost log', size=9.5, color=GREY, align='right')
    put(f'E{r}', f'=ROUND(SUM({L}!$F${LOG_FIRST}:$F${LOG_LAST}),2)', size=9.5, color=GREY, align='right', fmt=MONEY)
    ws.merge_cells(f'F{r}:G{r}'); put(f'F{r}', 'Logged with no category', size=9.5, color=GREY, align='right')
    put(f'H{r}', f'=ROUND(E{r}-E{TOTAL_ROW},2)', size=9.5, color=GREY, align='right', fmt=MONEYV)
    # profit
    section(24, 'Profit')
    ws.merge_cells('A25:C25'); put('A25', 'Original contract price'); inp('D25', d.get('contract'), align='right', fmt=MONEY); box('D25')
    ws.merge_cells('A26:C26'); put('A26', 'Approved change orders, price (net)'); inp('D26', d.get('co_price'), align='right', fmt=MONEY); box('D26')
    for col, text in (('D', 'Estimated'), ('E', 'Actual to date')):
        c = put(f'{col}27', text, bold=True, size=9.5, color='FFFFFF', align='right'); c.fill = PatternFill('solid', start_color=NAVY, end_color=NAVY)
    for col in 'ABC': ws[f'{col}27'].fill = PatternFill('solid', start_color=NAVY, end_color=NAVY)
    rows = ((28, 'Revised contract', '=ROUND(D25+D26,2)', '=D28', MONEY, False),
            (29, 'Cost', f'=D{TOTAL_ROW}', f'=E{TOTAL_ROW}', MONEY, False),
            (30, 'Gross profit', '=ROUND(D28-D29,2)', '=ROUND(E28-E29,2)', MONEYV, True),
            (31, 'Gross margin', '=IF(D28=0,"",D30/D28)', '=IF(E28=0,"",E30/E28)', PCTV, False))
    for r, label, fd, fe, fmt, bold in rows:
        ws.merge_cells(f'A{r}:C{r}'); put(f'A{r}', label, bold=bold)
        put(f'D{r}', fd, bold=bold, align='right', fmt=fmt); put(f'E{r}', fe, bold=bold, align='right', fmt=fmt)
        box(f'A{r}:E{r}')
    ws.merge_cells('A32:H32'); put('A32', 'Actual to date uses the costs in the log so far. Read it as final only when every bill and timecard is in.', size=9, color=GREY)
    # notes
    section(34, 'Notes: what went over, what came in under, and why')
    inp('A35:H38', d.get('notes'), wrap=True, valign='top'); box('A35:H38')
    for r in range(35, 39): ws.row_dimensions[r].height = 18

    # side panel, outside the print area
    def side(r, text, bold=False, color='000000', size=10, link=None):
        c = put(f'J{r}', text, bold=bold, color=color, size=size, wrap=True, valign='top')
        if link: c.hyperlink = link; c.font = Font(name='Arial', size=size, bold=True, color='0B4F9E', underline='single')
        return c
    side(1, 'How to use this sheet', bold=True, color=NAVY, size=12)
    side(2, 'Fill in the yellow cells. The other numbers are formulas.')
    side(3, 'This column does not print.', color=GREY)
    side(4, 'Show yellow on input cells (Yes or No)', bold=True)
    t = put('K4', highlight, bold=True, align='center'); t.protection = Protection(locked=False)
    t.fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW); box('K4')
    side(5, 'Set it to No before you print or save a PDF.', color=GREY)
    side(6, 'Enter the estimate at cost, before markup.')
    side(7, 'Actual cost is added up from the %s sheet.' % logname)
    side(8, 'Add the cost of each approved change order by category.')
    side(9, 'A credit change order is a negative number.')
    side(13, 'More than one job?', bold=True, color=NAVY, size=12)
    side(14, 'This file holds one job. The Job Costing Tracker gives each job its own sheet, with projected cost at completion and a Dashboard that pulls all jobs into one table.')
    ws.merge_cells('J14:K17'); ws['J14'].alignment = Alignment(wrap_text=True, vertical='top')
    side(18, 'See the Job Costing Tracker at hive10000.com', link=PRODUCT_URL)

    # validation
    def dv(kind, rngs, **kw):
        v = DataValidation(type=kind, allow_blank=True, **kw); ws.add_data_validation(v)
        for x in rngs: v.add(x)
    num = dict(operator='between', formula1='-100000000', formula2='100000000', showErrorMessage=True, errorTitle='Number needed', error='Enter a number. Use a minus sign for a credit.')
    dv('decimal', [f'B{a}:C{z}', f'B{HOURS_ROW}:C{HOURS_ROW}', 'D25', 'D26'], **num)
    dv('list', ['K4'], formula1='"Yes,No"', showErrorMessage=True, errorTitle='Yes or No', error='Enter Yes or No.')
    dv('date', ['H3', 'B9'], operator='greaterThan', formula1='36526', showErrorMessage=True, errorTitle='Date needed', error='Enter a date, for example 9/15/2026.')
    _finish(ws, inputs, 'K4', 'A1:H38')
    return inputs

def build_log(ws, sumname, data=None, highlight='Yes'):
    d = data or {}; inputs = []; put, inp, box = _tools(ws, inputs)
    S = "'%s'" % sumname
    for col, w in zip('ABCDEFGHI', (12, 25, 44, 16, 9, 14, 3, 46, 12)): ws.column_dimensions[col].width = w
    ws.merge_cells('A1:C1'); put('A1', 'Cost log', bold=True, size=17, color=NAVY); ws.row_dimensions[1].height = 27
    ws.merge_cells('D1:F1'); put('D1', f'=IF({S}!B6="","",{S}!B6)', bold=True, size=11, color=GREY, align='right')
    ws.merge_cells('A2:C2'); put('A2', 'One line for every bill, receipt and week of timecards on this job.', color=GREY)
    put('E2', 'Total', bold=True, align='right'); put('F2', f'=ROUND(SUM(F{LOG_FIRST}:F{LOG_LAST}),2)', bold=True, align='right', fmt=MONEY); box('F2')
    heads = (('A', 'Date', 'left'), ('B', 'Vendor or employee', 'left'), ('C', 'Description', 'left'), ('D', 'Category', 'left'), ('E', 'Hours', 'right'), ('F', 'Amount', 'right'))
    for col, text, al in heads:
        c = put(f'{col}4', text, bold=True, size=10, color='FFFFFF', align=al); c.fill = PatternFill('solid', start_color=NAVY, end_color=NAVY)
    log = d.get('log', [])
    for i, r in enumerate(range(LOG_FIRST, LOG_LAST + 1)):
        date, who, what, cat, hrs, amt = log[i] if i < len(log) else (None,) * 6
        inp(f'A{r}', date, fmt=DATE, align='left'); inp(f'B{r}', who); inp(f'C{r}', what); inp(f'D{r}', cat)
        inp(f'E{r}', hrs, align='right', fmt=HRS); inp(f'F{r}', amt, align='right', fmt=MONEY)
        box(f'A{r}:F{r}')
    def side(r, text, bold=False, color='000000', size=10):
        return put(f'H{r}', text, bold=bold, color=color, size=size, wrap=True, valign='top')
    side(1, 'How to use the cost log', bold=True, color=NAVY, size=12)
    side(2, 'Fill in the yellow cells. This column does not print.')
    side(3, 'Show yellow on input cells (Yes or No)', bold=True)
    t = put('I3', highlight, bold=True, align='center'); t.protection = Protection(locked=False)
    t.fill = PatternFill('solid', start_color=YELLOW, end_color=YELLOW); box('I3')
    side(5, 'Pick the category from the list. A line with no category is not counted on the %s sheet.' % sumname)
    ws.merge_cells('H5:I6'); ws['H5'].alignment = Alignment(wrap_text=True, vertical='top')
    side(7, 'Enter a bill when it arrives, not when you pay it.')
    side(8, 'Labor: hours in the Hours column, and hours x your hourly cost in Amount.')
    ws.merge_cells('H8:I9'); ws['H8'].alignment = Alignment(wrap_text=True, vertical='top')
    side(10, 'A credit or a return is a negative amount.')
    side(11, 'The log holds 50 lines.', color=GREY)
    def dv(kind, rngs, **kw):
        v = DataValidation(type=kind, allow_blank=True, **kw); ws.add_data_validation(v)
        for x in rngs: v.add(x)
    dv('list', [f'D{LOG_FIRST}:D{LOG_LAST}'], formula1='"%s"' % ','.join(CATS), showErrorMessage=True, errorTitle='Category', error='Pick one of the six categories from the list.')
    dv('decimal', [f'E{LOG_FIRST}:F{LOG_LAST}'], operator='between', formula1='-100000000', formula2='100000000', showErrorMessage=True, errorTitle='Number needed', error='Enter a number. Use a minus sign for a credit.')
    dv('date', [f'A{LOG_FIRST}:A{LOG_LAST}'], operator='greaterThan', formula1='36526', showErrorMessage=True, errorTitle='Date needed', error='Enter a date, for example 9/15/2026.')
    dv('list', ['I3'], formula1='"Yes,No"', showErrorMessage=True, errorTitle='Yes or No', error='Enter Yes or No.')
    _finish(ws, inputs, 'I3', f'A1:F{LOG_LAST}', protect_sort=True)
    ws.freeze_panes = 'A5'
    return inputs

def build_readme(ws):
    ws.column_dimensions['A'].width = 112; ws.sheet_view.showGridLines = False
    rows = [
        ('Job Cost Sheet (free)', 'h1'),
        ('A one-job cost sheet from Hive10000. It sets the estimated cost of a job beside its actual cost, category by category.', 'p'),
        ('', 'p'),
        ('How to use it', 'h2'),
        ('1. Open the Job Cost Sheet. Yellow cells are yours to fill in. The other numbers are formulas.', 'p'),
        ('2. Enter the original estimate for each category at cost, before markup. Enter the estimated labor hours.', 'p'),
        ('3. Enter the original contract price.', 'p'),
        ('4. On the Cost Log sheet enter one line for every bill, receipt and week of timecards. Pick the category from the list.', 'p'),
        ('5. For labor, enter the hours in the Hours column and hours x your hourly cost in the Amount column.', 'p'),
        ('6. When a change order is approved, add its cost to the Change orders (cost) column by category and its price to the Profit section.', 'p'),
        ('   A credit change order is a negative number. Leave pending change orders out.', 'p'),
        ('7. Read the variance by category. A negative number is over the estimate.', 'p'),
        ('8. Choose No in the Yes or No cell beside a sheet to turn off the yellow, then print or save as a PDF.', 'p'),
        ('   Each sheet prints on one US Letter page.', 'p'),
        ('', 'p'),
        ('What the formulas do', 'h2'),
        ('Revised estimate = original estimate + change orders (cost).', 'p'),
        ('Actual cost = the sum of the cost log amounts in that category.', 'p'),
        ('Variance = revised estimate - actual cost. Variance % = variance / revised estimate.', 'p'),
        ('% spent = actual cost / revised estimate.', 'p'),
        ('Labor hours, actual = the sum of the Hours column on cost log lines in the Labor category.', 'p'),
        ('Logged with no category = total of the cost log - total actual cost. It should be $0.00.', 'p'),
        ('Revised contract = original contract price + approved change orders, price.', 'p'),
        ('Gross profit = revised contract - cost. Gross margin = gross profit / revised contract.', 'p'),
        ('', 'p'),
        ('Things to know', 'h2'),
        ('The Example and Example Log sheets show a finished job. The company, client, job and amounts on them are fictional.', 'p'),
        ('The cost log holds 50 lines. Overhead (office, insurance, trucks) does not belong on a job cost sheet.', 'p'),
        ('During a job the Actual to date column shows cost so far. This sheet does not forecast the final cost.', 'p'),
        ('The category names on the Job Cost Sheet and in the Cost Log list must stay the same for the totals to work.', 'p'),
        ('The sheets are protected with no password so a stray keystroke cannot break a formula.', 'p'),
        ('To change the layout in Excel, choose Review, then Unprotect Sheet.', 'p'),
        ('', 'p'),
        ('When one job is not enough', 'h2'),
        ('This file holds one job. The Hive10000 Job Costing Tracker is a separate paid Excel workbook. Each job gets its own sheet', 'p'),
        ('with the estimate by category, a cost log that feeds the actuals, percent spent, and projected cost at completion.', 'p'),
        ('A Dashboard pulls all jobs into one table with a budget status in red, amber or green.', 'p'),
        ('See the Job Costing Tracker', 'link', PRODUCT_URL),
        ('Guide: estimate versus actual, how to cost a job in a spreadsheet', 'link', GUIDE_URL),
        ('Where this free sheet came from', 'link', PAGE_URL),
        ('', 'p'),
        ('License and notices', 'h2'),
        ('Free to use and change inside your own business, on any number of jobs. Do not resell or republish the file.', 'p'),
        ('Built with the assistance of AI tools and reviewed for formula accuracy. Sample data is fictional.', 'p'),
        ('Not accounting, legal or tax advice. Ask your accountant how job costs should be treated in your books.', 'p'),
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
    s = wb.active; s.title = 'Job Cost Sheet'; build_summary(s, 'Cost Log', None, 'Yes')
    build_log(wb.create_sheet('Cost Log'), 'Job Cost Sheet', None, 'Yes')
    build_summary(wb.create_sheet('Example'), 'Example Log', EXAMPLE, 'No')
    build_log(wb.create_sheet('Example Log'), 'Example', EXAMPLE, 'No')
    build_readme(wb.create_sheet('Read Me'))
    wb.active = 0
    wb.properties.creator = 'Hive10000'; wb.properties.lastModifiedBy = 'Hive10000'
    wb.properties.title = 'Job Cost Sheet (free)'
    wb.properties.description = 'Free one-job cost sheet from Hive10000. https://hive10000.com/free-job-cost-sheet-excel.html'
    wb.save(OUT); print('wrote', OUT)

if __name__ == '__main__':
    main()
