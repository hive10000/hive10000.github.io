#!/usr/bin/env python3
"""Test Construction_Estimate_Free.xlsx. Usage: python3 test_free_estimate.py <file.xlsx> <empty work folder>
Needs openpyxl, LibreOffice (soffice), pdfinfo and pdftotext. Recalculates the workbook in LibreOffice and compares
every formula result with the expected values and with an independent calculation on random inputs."""
import sys, os, subprocess, random, datetime, zipfile
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_free_estimate import EXAMPLE, EXAMPLE_EXPECTED, EXAMPLE_EXPECTED_PCT, CATS, FIRST, LAST, PRODUCT_URL, GUIDE_URL, PAGE_URL
src, work = sys.argv[1], sys.argv[2]
os.makedirs(work, exist_ok=True); fails = []; n = [0]
def check(name, ok, detail=''):
    n[0] += 1
    print(('PASS ' if ok else 'FAIL ') + name + (' ' + str(detail) if (detail != '' and not ok) else ''))
    if not ok: fails.append(name)
def recalc(path, tag):
    out = os.path.join(work, tag); os.makedirs(out, exist_ok=True)
    subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', out, path], capture_output=True, timeout=180)
    return openpyxl.load_workbook(os.path.join(out, os.path.basename(path)), data_only=True)
def D(x): return Decimal(str(x))
def r2(x): return float(D(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))   # exact decimal, ties away from zero for positives
def asdate(v): return v.date() if isinstance(v, datetime.datetime) else v
def empty(v): return v in (None, '')
ROWS = range(FIRST, LAST + 1)

# 1. structure of the file as built
wb = openpyxl.load_workbook(src)
check('sheet names', wb.sheetnames == ['Estimate', 'Example', 'Read Me'], wb.sheetnames)
check('no macros', not any('vba' in x.lower() for x in zipfile.ZipFile(src).namelist()))
check('creator', wb.properties.creator == 'Hive10000', wb.properties.creator)
FORMULAS = ['F%d' % r for r in ROWS] + ['F36', 'F38', 'E10'] + ['I%d' % r for r in range(38, 45)] + ['I48', 'I49', 'I50']
INPUTS = ['A1', 'A2', 'A3', 'A4', 'F2', 'F3', 'F4', 'B7', 'B8', 'B9', 'B10', 'A13', 'F37', 'A41', 'B43', 'A45', 'I4', 'I47', 'A51', 'D51', 'A53', 'D53'] + ['%s%d' % (c, r) for r in ROWS for c in 'ACDEH']
for name in ('Estimate', 'Example'):
    ws = wb[name]
    check(name + ' protected', ws.protection.sheet is True)
    check(name + ' print area A1:F54', ws.print_area in ("'%s'!$A$1:$F$54" % name, '$A$1:$F$54', 'A1:F54'), ws.print_area)
    check(name + ' fit to one page', ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1 and ws.sheet_properties.pageSetUpPr.fitToPage)
    check(name + ' formula cells locked', all(ws[c].protection.locked and str(ws[c].value).startswith('=') for c in FORMULAS), [c for c in FORMULAS if not (ws[c].protection.locked and str(ws[c].value).startswith('='))])
    check(name + ' input cells unlocked', all(not ws[c].protection.locked for c in INPUTS), [c for c in INPUTS if ws[c].protection.locked])
    locked_typed = [c.coordinate for row in ws.iter_rows() for c in row if c.protection.locked is False and str(c.value or '').startswith('=')]
    check(name + ' no formula in an unlocked cell', not locked_typed, locked_typed)
    links = [c.hyperlink.target for row in ws.iter_rows() for c in row if c.hyperlink]
    check(name + ' one link, to the paid workbook page', links == [PRODUCT_URL], links)
    check(name + ' category names in the panel equal the list', [ws['H%d' % r].value for r in range(38, 44)] == CATS)
    dvs = [(str(v.sqref), v.formula1) for v in ws.data_validations.dataValidation if v.type == 'list']
    check(name + ' category dropdown on H20:H35 lists the six categories', ('H%d:H%d' % (FIRST, LAST), '"%s"' % ','.join(CATS)) in dvs, dvs)
check('blank form has no line data', all(wb['Estimate']['%s%d' % (c, r)].value is None for r in ROWS for c in 'ACDEH'))
rm = wb['Read Me']; text = ' '.join(str(c.value) for row in rm.iter_rows() for c in row if c.value)
check('Read Me AI line', 'Built with the assistance of AI tools and reviewed for formula accuracy' in text)
check('Read Me not-advice line', 'Not accounting, legal or tax advice' in text)
check('Read Me links', [c.hyperlink.target for row in rm.iter_rows() for c in row if c.hyperlink] == [PRODUCT_URL, GUIDE_URL, PAGE_URL])
alltext = ' '.join(str(c.value) for ws in wb for row in ws.iter_rows() for c in row if c.value)
check('no em or en dash', '—' not in alltext and '–' not in alltext)
check('no owner name, no "built by"', all(w not in alltext for w in ('Burkhardt', 'Steve', 'Coach')) and 'built by' not in alltext.lower())
check('no price of a Hive10000 product in the file', '$19' not in alltext and '$59' not in alltext and '$29' not in alltext)
check('the word fictional is on the Example sheet and in the Read Me', 'fictional' in str(wb['Example']['A1'].value) and 'fictional' in text)

# 2. the example data adds up the way the guides say (independent arithmetic, no spreadsheet)
tot = {c: Decimal('0') for c in CATS}; hours = Decimal('0')
for item, qty, unit, price, cat in EXAMPLE['lines']:
    tot[cat] += (D(qty) if qty is not None else Decimal(1)) * D(price)
    if cat == 'Labor': hours += D(qty)
GUIDE5_COST = {'Materials': '14200.00', 'Labor': '9860.00', 'Equipment': '420.00', 'Subcontractors': '12900.00', 'Permits': '640.00', 'Other': '780.00'}
for c in CATS:
    check('example %s price is 1.25 x guide 5 estimated cost' % c, tot[c] == D(GUIDE5_COST[c]) * D('1.25'), tot[c])
check('example total is $48,500.00', sum(tot.values()) == D('48500.00'), sum(tot.values()))
check('example cost is $38,800.00, the sum of guide 5 category costs', D(EXAMPLE['cost']) == sum(D(v) for v in GUIDE5_COST.values()) == D('38800.00'))
check('example labor is 170 hours at $72.50, which is $58.00 x 1.25', hours == 170 and all(D(p) == D('58.00') * D('1.25') for i, q, u, p, c in EXAMPLE['lines'] if c == 'Labor'))

# 3. recalculated values: blank form and example
rc = recalc(src, 'r0'); b = rc['Estimate']; e = rc['Example']
check('blank form totals are zero', [b[c].value for c in ('F36', 'F38', 'I38', 'I39', 'I40', 'I41', 'I42', 'I43', 'I44')] == [0] * 9, [b[c].value for c in ('F36', 'F38', 'I38', 'I44')])
check('blank form line amounts, good-until date and margin cells are empty', all(empty(b['F%d' % r].value) for r in ROWS) and all(empty(b[c].value) for c in ('E10', 'I48', 'I49', 'I50')))
errs = [(ws.title, c.coordinate, c.value) for ws in rc for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('#')]
check('no error values anywhere', not errs, errs)
for k, v in EXAMPLE_EXPECTED.items():
    got = asdate(e[k].value)
    check('example %s = %s' % (k, v), (got == v) if isinstance(v, datetime.date) else (got is not None and abs(got - v) < 0.005), got)
for k, v in EXAMPLE_EXPECTED_PCT.items():
    check('example %s = %.1f%%' % (k, v), e[k].value is not None and abs(e[k].value * 100 - v) < 0.0001, e[k].value)
check('example line 16 is empty', empty(e['F35'].value))

# 4. random cases against an independent calculation
random.seed(20261214)
for case in range(30):
    w = openpyxl.load_workbook(src); ws = w['Estimate']; exp = {}; sub = Decimal('0'); cat_tot = {c: Decimal('0') for c in CATS}; nocat = Decimal('0')
    for r in ROWS:
        mode = random.choice(['full', 'lump', 'blank', 'credit', 'frac', 'full'])
        if case == 0: mode = 'blank'
        if case == 1: mode = 'full'
        if mode == 'blank': exp[r] = None; continue
        qty = None if mode == 'lump' else (round(random.uniform(0.25, 400), 2) if mode == 'frac' else random.randint(1, 250))
        price = round(random.uniform(0.05, 9500), 2) * (-1 if mode == 'credit' else 1)
        cat = random.choice(CATS + [None, None, 'labor', 'MATERIALS'])
        ws['A%d' % r] = 'line'; ws['C%d' % r] = qty; ws['E%d' % r] = price; ws['H%d' % r] = cat
        amt = D(r2(abs(D(1 if qty is None else qty) * D(price)))) * (-1 if price < 0 else 1)   # round the size, keep the sign: Excel's ROUND rounds halves away from zero
        exp[r] = float(amt); sub += amt
        if cat is None: nocat += amt
        else: cat_tot[[c for c in CATS if c.lower() == cat.lower()][0]] += amt
    tax = random.choice([None, None, 0, round(random.uniform(1, 9000), 2)]); ws['F37'] = tax
    total = sub + D(tax or 0)
    day = random.choice([None, datetime.date(2026, 12, 14), datetime.date(2027, 2, 15), datetime.date(2028, 2, 1)]); days = random.choice([None, 0, 15, 30, 45, 90])
    ws['F3'] = day; ws['F4'] = days
    cost = random.choice([None, 0, round(random.uniform(100, 400000), 2)]); ws['I47'] = cost
    p = os.path.join(work, 'case%02d.xlsx' % case); w.save(p); g = recalc(p, 'c%02d' % case)['Estimate']
    ok = True; notes = []
    def near(c, x):
        v = g[c].value
        if v is None or v == '' or abs(v - float(x)) >= 0.005: notes.append((c, v, float(x))); return False
        return True
    for r in ROWS:
        v = g['F%d' % r].value
        good = empty(v) if exp[r] is None else (not empty(v) and abs(v - exp[r]) < 0.005)
        if not good: ok = False; notes.append(('F%d' % r, v, exp[r]))
    ok &= near('F36', sub); ok &= near('F38', total)
    for r, c in zip(range(38, 44), CATS): ok &= near('I%d' % r, cat_tot[c])
    ok &= near('I44', nocat)
    gu = asdate(g['E10'].value); want = None if (day is None or days is None) else day + datetime.timedelta(days=days)
    if (empty(gu)) != (want is None) or (want is not None and gu != want): ok = False; notes.append(('E10', gu, want))
    if cost is None:
        if not all(empty(g[c].value) for c in ('I48', 'I49', 'I50')): ok = False; notes.append(('margin cells not empty', g['I48'].value))
    else:
        ok &= near('I48', sub - D(cost))
        if sub == 0:
            if not empty(g['I49'].value): ok = False; notes.append(('I49', g['I49'].value, 'empty'))
        elif abs(g['I49'].value - float((sub - D(cost)) / sub)) > 1e-9: ok = False; notes.append(('I49', g['I49'].value))
        if cost == 0:
            if not empty(g['I50'].value): ok = False; notes.append(('I50', g['I50'].value, 'empty'))
        elif abs(g['I50'].value - float((sub - D(cost)) / D(cost))) > 1e-9: ok = False; notes.append(('I50', g['I50'].value))
    check('random case %d (subtotal %.2f, tax %s, days %s, cost %s)' % (case, sub, tax, days, cost), ok, notes)

# 5. prints on one page per sheet
out = os.path.join(work, 'pdf'); os.makedirs(out, exist_ok=True)
subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', out, src], capture_output=True, timeout=180)
pdf = os.path.join(out, os.path.basename(src)[:-5] + '.pdf')
info = subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout
check('PDF is 3 pages, one per sheet, US Letter', 'Pages:           3' in info and '612 x 792' in info, info)
pages = subprocess.run(['pdftotext', '-layout', pdf, '-'], capture_output=True, text=True).stdout.split('\f')
for i in (0, 1):
    low = pages[i].lower()
    check('printed page %d has no side-panel text and no site address' % (i + 1), all(x not in low for x in ('how to use this form', 'hive10000', 'category', 'gross margin', 'markup on cost', 'does not print')))
check('printed example shows the total, the good-until date and all 15 lines', '$48,500.00' in pages[1] and '09/02/2026' in pages[1] and all(l[0] in pages[1] for l in EXAMPLE['lines']))
check('printed example does not show the cost, the profit or a category name', all(x not in pages[1] for x in ('$38,800.00', '$9,700.00', 'Subcontractors', '20.0%', '25.0%')))
check('printed blank form has every label', all(x in pages[0] for x in ('ESTIMATE', 'Estimate no.', 'Good until', 'Scope of work', 'Unit price', 'Subtotal', 'Sales tax', 'Total estimate', 'Not included', 'Payment terms', 'Contractor', 'Client, accepting this estimate', 'Signature')))
print('\nCHECKS: %d  FAILED: %d' % (n[0], len(fails)), fails); sys.exit(1 if fails else 0)
