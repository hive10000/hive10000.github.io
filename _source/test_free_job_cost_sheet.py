#!/usr/bin/env python3
"""Test Job_Cost_Sheet_Free.xlsx. Usage: python3 test_free_job_cost_sheet.py <file.xlsx> <empty work folder>
Needs openpyxl, LibreOffice (soffice), pdfinfo and pdftotext. Recalculates the workbook in LibreOffice and compares every
formula result with the expected values and with an independent calculation on random inputs."""
import sys, os, subprocess, random, datetime, zipfile
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_free_job_cost_sheet import EXAMPLE, EXAMPLE_EXPECTED, EXAMPLE_EXPECTED_PCT, CATS, CAT_ROWS, TOTAL_ROW, HOURS_ROW, CHECK_ROW, LOG_FIRST, LOG_LAST
src, work = sys.argv[1], sys.argv[2]
os.makedirs(work, exist_ok=True); fails = []
def check(name, ok, detail=''):
    print(('PASS ' if ok else 'FAIL ') + name + (' ' + str(detail) if detail else ''))
    if not ok: fails.append(name)
def recalc(path, tag):
    out = os.path.join(work, tag); os.makedirs(out, exist_ok=True)
    subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', out, path], capture_output=True, timeout=180)
    return openpyxl.load_workbook(os.path.join(out, os.path.basename(path)), data_only=True)
def D(x): return Decimal(str(x))
def r2(x): return float(D(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
PRODUCT = 'https://hive10000.com/job-costing-tracker-template.html'

# 1. structure of the file as built
wb = openpyxl.load_workbook(src)
check('sheet names', wb.sheetnames == ['Job Cost Sheet', 'Cost Log', 'Example', 'Example Log', 'Read Me'], wb.sheetnames)
check('no macros', not any('vba' in n.lower() for n in zipfile.ZipFile(src).namelist()))
check('creator', wb.properties.creator == 'Hive10000', wb.properties.creator)
SUMF = ['%s%d' % (c, r) for r in list(CAT_ROWS) + [TOTAL_ROW] for c in 'DEFGH'] + ['B%d' % TOTAL_ROW, 'C%d' % TOTAL_ROW] + \
       ['%s%d' % (c, HOURS_ROW) for c in 'DEFGH'] + ['E%d' % CHECK_ROW, 'H%d' % CHECK_ROW] + ['%s%d' % (c, r) for r in (28, 29, 30, 31) for c in 'DE']
SUMI = ['A1', 'A2', 'A3', 'H2', 'H3', 'B6', 'B7', 'B8', 'B9', 'D25', 'D26', 'A35', 'K4'] + ['%s%d' % (c, r) for r in list(CAT_ROWS) + [HOURS_ROW] for c in 'BC']
for name, log in (('Job Cost Sheet', 'Cost Log'), ('Example', 'Example Log')):
    ws = wb[name]
    check(name + ' protected', ws.protection.sheet is True)
    check(name + ' print area', ws.print_area.replace('$', '').split('!')[-1] == 'A1:H38', ws.print_area)
    check(name + ' fit to one page', ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1 and ws.sheet_properties.pageSetUpPr.fitToPage)
    check(name + ' formula cells locked', all(ws[c].protection.locked and str(ws[c].value).startswith('=') for c in SUMF))
    check(name + ' input cells unlocked', all(not ws[c].protection.locked for c in SUMI))
    check(name + ' category names', [ws['A%d' % r].value for r in CAT_ROWS] == CATS)
    check(name + ' actuals read the right log', all(("'%s'!" % log) in ws['E%d' % r].value for r in list(CAT_ROWS) + [HOURS_ROW, CHECK_ROW]))
    links = [c.hyperlink.target for row in ws.iter_rows() for c in row if c.hyperlink]
    check(name + ' link to paid workbook', links == [PRODUCT], links)
    lg = wb[log]
    check(log + ' protected', lg.protection.sheet is True)
    check(log + ' print area', lg.print_area.replace('$', '').split('!')[-1] == 'A1:F%d' % LOG_LAST, lg.print_area)
    check(log + ' fit to one page', lg.page_setup.fitToWidth == 1 and lg.page_setup.fitToHeight == 1 and lg.sheet_properties.pageSetUpPr.fitToPage)
    check(log + ' 50 input lines unlocked', LOG_LAST - LOG_FIRST + 1 == 50 and all(not lg['%s%d' % (c, r)].protection.locked for r in range(LOG_FIRST, LOG_LAST + 1) for c in 'ABCDEF'))
    check(log + ' total locked', lg['F2'].protection.locked and str(lg['F2'].value).startswith('='))
    dvs = [v for v in lg.data_validations.dataValidation if v.type == 'list' and 'D%d' % LOG_FIRST in str(v.sqref)]
    check(log + ' category list matches the summary', len(dvs) == 1 and dvs[0].formula1 == '"%s"' % ','.join(CATS), [v.formula1 for v in dvs])
    check(log + ' has no link', not [c for row in lg.iter_rows() for c in row if c.hyperlink])
rm = wb['Read Me']; text = ' '.join(str(c.value) for row in rm.iter_rows() for c in row if c.value)
check('Read Me AI line', 'Built with the assistance of AI tools and reviewed for formula accuracy' in text)
check('Read Me not-advice line', 'Not accounting, legal or tax advice' in text)
check('Read Me links', [c.hyperlink.target for row in rm.iter_rows() for c in row if c.hyperlink] == [PRODUCT, 'https://hive10000.com/guides/estimate-vs-actual-job-costing.html', 'https://hive10000.com/free-job-cost-sheet-excel.html'])
alltext = ' '.join(str(c.value) for ws in wb for row in ws.iter_rows() for c in row if c.value)
check('no dashes', '—' not in alltext and '–' not in alltext)
check('no owner name, no "built by"', 'Burkhardt' not in alltext and 'Steve' not in alltext and 'built by' not in alltext.lower())
check('no price in the file', '$19' not in alltext and '$59' not in alltext)
check('example log has 29 lines, all with a category from the list', len(EXAMPLE['log']) == 29 and all(l[3] in CATS for l in EXAMPLE['log']))
check('example log is in date order', [l[0] for l in EXAMPLE['log']] == sorted(l[0] for l in EXAMPLE['log']))
check('example labor amounts are hours x $58.00', all(abs(l[4] * 58.0 - l[5]) < 0.005 for l in EXAMPLE['log'] if l[3] == 'Labor') and all(l[4] is None for l in EXAMPLE['log'] if l[3] != 'Labor'))
# the example log through the end of week three (Sep 25) must equal the cost to date in the guide on projected cost
wk3 = {c: r2(sum(D(l[5]) for l in EXAMPLE['log'] if l[3] == c and l[0] <= datetime.date(2026, 9, 25))) for c in CATS}
check('example log through Sep 25 equals the week-three cost to date in guide 6', wk3 == {'Materials': 9912.00, 'Labor': 6264.00, 'Equipment': 365.00, 'Subcontractors': 5150.00, 'Permits': 640.00, 'Other': 505.00}, wk3)
check('example labor hours through Sep 25 are 108', sum(l[4] for l in EXAMPLE['log'] if l[3] == 'Labor' and l[0] <= datetime.date(2026, 9, 25)) == 108)

# 2. recalculated values: blank sheets and example
rc = recalc(src, 'r0'); b = rc['Job Cost Sheet']; e = rc['Example']
zero = ['%s%d' % (c, r) for r in list(CAT_ROWS) + [TOTAL_ROW] for c in 'DEF'] + ['E%d' % CHECK_ROW, 'H%d' % CHECK_ROW, 'D28', 'E28', 'D29', 'E29', 'D30', 'E30']
check('blank sheet totals are zero', all(b[c].value == 0 for c in zero), [(c, b[c].value) for c in zero if b[c].value != 0])
check('blank sheet percents are empty', all(b[c].value in (None, '') for c in ['%s%d' % (c, r) for r in list(CAT_ROWS) + [TOTAL_ROW, HOURS_ROW] for c in 'GH'] + ['D31', 'E31']))
check('blank cost log total is zero and job name empty', rc['Cost Log']['F2'].value == 0 and rc['Cost Log']['D1'].value in (None, ''))
errs = [(ws.title, c.coordinate, c.value) for ws in rc for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('#')]
check('no error values anywhere', not errs, errs)
for k, v in EXAMPLE_EXPECTED.items():
    check('example %s = %s' % (k, v), e[k].value is not None and abs(e[k].value - v) < 0.005, e[k].value)
for k, v in EXAMPLE_EXPECTED_PCT.items():
    got = e[k].value
    check('example %s shows %.1f%%' % (k, v), got is not None and abs(round(got * 100, 1) - v) < 0.001, got)
check('example log total and job name', abs(rc['Example Log']['F2'].value - 41712.00) < 0.005 and rc['Example Log']['D1'].value == 'Kitchen remodel')

# 3. random cases against an independent calculation
random.seed(20261210)
for case in range(30):
    w = openpyxl.load_workbook(src); ws = w['Job Cost Sheet']; lg = w['Cost Log']
    est = {}; co = {}
    for r, cat in zip(CAT_ROWS, CATS):
        est[cat] = random.choice([None, 0, round(random.uniform(50, 90000), 2)]) if case else None
        co[cat] = random.choice([None, None, round(random.uniform(-3000, 6000), 2)]) if case else None
        ws['B%d' % r] = est[cat]; ws['C%d' % r] = co[cat]
    eh = random.choice([None, 0, random.randint(8, 900), 162.5]); ch = random.choice([None, 0, -7, 15, 4.5])
    ws['B%d' % HOURS_ROW] = eh; ws['C%d' % HOURS_ROW] = ch
    contract = random.choice([None, round(random.uniform(1000, 400000), 2)]); cop = random.choice([None, round(random.uniform(-5000, 20000), 2)])
    ws['D25'] = contract; ws['D26'] = cop
    act = {c: D(0) for c in CATS}; hours = D(0); logtotal = D(0)
    n = 0 if case == 0 else random.choice([1, 5, 20, 50])
    for r in range(LOG_FIRST, LOG_FIRST + n):
        cat = random.choice(CATS + CATS + [None, 'Misc', 'labor', 'LABOR'])     # blank, unknown, and a different case
        amt = round(random.uniform(-500, 9000), 2); hrs = random.choice([None, None, random.randint(1, 60), 7.5])
        lg['A%d' % r] = datetime.date(2026, 12, 10); lg['B%d' % r] = 'vendor'; lg['D%d' % r] = cat; lg['E%d' % r] = hrs; lg['F%d' % r] = amt
        logtotal += D(amt)
        key = next((c for c in CATS if cat and c.lower() == cat.lower()), None)  # SUMIF does not tell upper case from lower
        if key: act[key] += D(amt)
        if key == 'Labor' and hrs: hours += D(hrs)
    p = os.path.join(work, 'case%02d.xlsx' % case); w.save(p); g = recalc(p, 'c%02d' % case)['Job Cost Sheet']
    notes = []
    def cmp(ref, want, tol=0.005):
        v = g[ref].value
        if want is None: good = v in (None, '')
        else: good = v is not None and v != '' and abs(v - want) < tol
        if not good: notes.append((ref, v, want))
    tb = tc = td = te = D(0)
    for r, cat in zip(CAT_ROWS, CATS):
        rev = D(r2(D(est[cat] or 0) + D(co[cat] or 0))); a = D(r2(act[cat])); var = D(r2(rev - a))
        cmp('D%d' % r, float(rev)); cmp('E%d' % r, float(a)); cmp('F%d' % r, float(var))
        cmp('G%d' % r, None if rev == 0 else float(var / rev), 1e-9); cmp('H%d' % r, None if rev == 0 else float(a / rev), 1e-9)
        tb += D(est[cat] or 0); tc += D(co[cat] or 0); td += rev; te += a
    r = TOTAL_ROW; tvar = D(r2(td - te))
    cmp('B%d' % r, r2(tb)); cmp('C%d' % r, r2(tc)); cmp('D%d' % r, r2(td)); cmp('E%d' % r, r2(te)); cmp('F%d' % r, float(tvar))
    cmp('G%d' % r, None if td == 0 else float(tvar / D(r2(td))), 1e-9); cmp('H%d' % r, None if td == 0 else float(D(r2(te)) / D(r2(td))), 1e-9)
    rh = D(eh or 0) + D(ch or 0); r = HOURS_ROW
    cmp('D%d' % r, float(rh), 1e-9); cmp('E%d' % r, float(hours), 1e-9); cmp('F%d' % r, float(rh - hours), 1e-9)
    cmp('G%d' % r, None if rh == 0 else float((rh - hours) / rh), 1e-9); cmp('H%d' % r, None if rh == 0 else float(hours / rh), 1e-9)
    cmp('E%d' % CHECK_ROW, r2(logtotal)); cmp('H%d' % CHECK_ROW, r2(D(r2(logtotal)) - D(r2(te))))
    rc_ = D(r2(D(contract or 0) + D(cop or 0)))
    cmp('D28', float(rc_)); cmp('E28', float(rc_)); cmp('D29', r2(td)); cmp('E29', r2(te))
    gpe = D(r2(rc_ - D(r2(td)))); gpa = D(r2(rc_ - D(r2(te))))
    cmp('D30', float(gpe)); cmp('E30', float(gpa))
    cmp('D31', None if rc_ == 0 else float(gpe / rc_), 1e-9); cmp('E31', None if rc_ == 0 else float(gpa / rc_), 1e-9)
    check('random case %d (%d log lines, revised estimate %.2f, actual %.2f)' % (case, n, td, te), not notes, notes)

# 4. prints on one page per sheet
out = os.path.join(work, 'pdf'); os.makedirs(out, exist_ok=True)
subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', out, src], capture_output=True, timeout=180)
pdf = os.path.join(out, os.path.basename(src)[:-5] + '.pdf')
info = subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout
check('PDF is 5 pages, one per sheet, US Letter', 'Pages:           5' in info and '612 x 792' in info)
pages = subprocess.run(['pdftotext', '-layout', pdf, '-'], capture_output=True, text=True).stdout.split('\f')
check('printed sheets have no side-panel text', all('How to use' not in pages[i] and 'hive10000' not in pages[i].lower() for i in range(4)))
check('printed example shows $41,712.00, -$1,520.00, 17.0% and 196', all(s in pages[2] for s in ('$41,712.00', '-$1,520.00', '17.0%', '196')))
check('printed example log shows all 29 lines', pages[3].count('/2026') == 29 and 'Portable toilet, weeks 4 to 6' in pages[3] and 'Plywood, joist lumber, adhesive (CO 002)' in pages[3])
print('\nFAILED: %d' % len(fails), fails); sys.exit(1 if fails else 0)
