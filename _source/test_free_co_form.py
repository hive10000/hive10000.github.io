#!/usr/bin/env python3
"""Test Change_Order_Form_Free.xlsx. Usage: python3 test_free_co_form.py <file.xlsx> <empty work folder>
Needs openpyxl and LibreOffice (soffice). Recalculates the workbook in LibreOffice and compares every formula result
with the expected values and with an independent calculation on random inputs."""
import sys, os, subprocess, random, datetime, shutil, zipfile
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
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
def r2(x): return float(D(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))   # exact decimal, ties away from zero, as a person would round
def asdate(v): return v.date() if isinstance(v, datetime.datetime) else v

# 1. structure of the file as built
wb = openpyxl.load_workbook(src)
check('sheet names', wb.sheetnames == ['Change Order', 'Example', 'Read Me'], wb.sheetnames)
check('no macros', not any(n.lower().endswith('.bin') and 'vba' in n.lower() for n in zipfile.ZipFile(src).namelist()))
check('creator', wb.properties.creator == 'Hive10000', wb.properties.creator)
FORMULAS = ['F%d' % r for r in range(20, 31)] + ['F35', 'F36', 'F37', 'F42']
for name in ('Change Order', 'Example'):
    ws = wb[name]
    check(name + ' protected', ws.protection.sheet is True)
    check(name + ' print area', ws.print_area in ("'%s'!$A$1:$F$53" % name, '$A$1:$F$53', 'A1:F53'), ws.print_area)
    check(name + ' fit to one page', ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1 and ws.sheet_properties.pageSetUpPr.fitToPage)
    check(name + ' formula cells locked', all(ws[c].protection.locked and str(ws[c].value).startswith('=') for c in FORMULAS))
    inputs = ['A1', 'F2', 'F3', 'B7', 'B8', 'B9', 'B10', 'E10', 'A13', 'B16', 'E29', 'F33', 'F34', 'F40', 'F41', 'A44', 'I4'] + ['%s%d' % (c, r) for r in range(20, 28) for c in 'ACDE']
    check(name + ' input cells unlocked', all(not ws[c].protection.locked for c in inputs))
    links = [c.hyperlink.target for row in ws.iter_rows() for c in row if c.hyperlink]
    check(name + ' link to paid workbook', links == ['https://hive10000.com/change-order-log-template.html'], links)
rm = wb['Read Me']; text = ' '.join(str(c.value) for row in rm.iter_rows() for c in row if c.value)
check('Read Me AI line', 'Built with the assistance of AI tools and reviewed for formula accuracy' in text)
check('Read Me not-advice line', 'Not accounting, legal or tax advice' in text)
check('Read Me links', [c.hyperlink.target for row in rm.iter_rows() for c in row if c.hyperlink] == ['https://hive10000.com/change-order-log-template.html', 'https://hive10000.com/guides/change-order-log-what-to-record.html', 'https://hive10000.com/free-change-order-form-excel.html'])
alltext = ' '.join(str(c.value) for ws in wb for row in ws.iter_rows() for c in row if c.value)
check('no dashes', '—' not in alltext and '–' not in alltext)
check('no owner name, no "built by"', 'Burkhardt' not in alltext and 'built by' not in alltext.lower())
check('no price in the file', '$19' not in alltext and '$59' not in alltext)

# 2. recalculated values: blank form and example
from make_free_co_form import EXAMPLE_EXPECTED
rc = recalc(src, 'r0'); b = rc['Change Order']; e = rc['Example']
check('blank form totals are zero', [b[c].value for c in ('F28', 'F29', 'F30', 'F35', 'F36', 'F37')] == [0] * 6, [b[c].value for c in ('F28', 'F29', 'F30', 'F35', 'F36', 'F37')])
check('blank form line amounts and new date are empty', all(b['F%d' % r].value in (None, '') for r in range(20, 28)) and b['F42'].value in (None, ''))
errs = [(ws.title, c.coordinate, c.value) for ws in rc for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('#')]
check('no error values anywhere', not errs, errs)
for k, v in EXAMPLE_EXPECTED.items():
    got = asdate(e[k].value)
    check('example %s = %s' % (k, v), (got == v) if isinstance(v, datetime.date) else abs(got - v) < 0.005, got)

# 3. random cases against an independent calculation
random.seed(20261201)
for case in range(30):
    w = openpyxl.load_workbook(src); ws = w['Change Order']; exp = {}; sub = 0.0
    for r in range(20, 28):
        mode = random.choice(['full', 'lump', 'blank', 'credit', 'frac'])
        if case == 0: mode = 'blank'
        if mode == 'blank': exp[r] = None; continue
        qty = None if mode == 'lump' else (round(random.uniform(0.25, 40), 2) if mode == 'frac' else random.randint(1, 60))
        cost = round(random.uniform(0.05, 950), 2) * (-1 if mode == 'credit' else 1)
        ws['A%d' % r] = 'line'; ws['C%d' % r] = qty; ws['E%d' % r] = cost
        exp[r] = r2(D(1 if qty is None else qty) * D(cost)); sub = float(D(sub) + D(exp[r]))
    sub = r2(sub); mk = random.choice([None, 0, 0.1, 0.15, 0.2, 0.275, 0.333]); ws['E29'] = mk
    markup = r2(D(sub) * D(mk or 0)); total = r2(D(sub) + D(markup))
    orig = round(random.uniform(1000, 900000), 2); prev = round(random.uniform(-20000, 60000), 2); ws['F33'] = orig; ws['F34'] = prev
    days = random.choice([None, 0, 1, 3, 14, -2, 45]); before = random.choice([None, datetime.date(2026, 12, 30), datetime.date(2027, 2, 26), datetime.date(2028, 2, 28)])
    ws['F40'] = days; ws['F41'] = before
    p = os.path.join(work, 'case%02d.xlsx' % case); w.save(p); g = recalc(p, 'c%02d' % case)['Change Order']
    ok = True; notes = []
    for r in range(20, 28):
        v = g['F%d' % r].value
        if exp[r] is None: good = v in (None, '')
        else: good = v is not None and v != '' and abs(v - exp[r]) < 0.005
        if not good: ok = False; notes.append(('F%d' % r, v, exp[r]))
    for c, x in (('F28', sub), ('F29', markup), ('F30', total), ('F35', r2(D(orig) + D(prev))), ('F36', total), ('F37', r2(D(orig) + D(prev) + D(total)))):
        if abs(g[c].value - x) >= 0.005: ok = False; notes.append((c, g[c].value, x))
    nd = asdate(g['F42'].value)
    want = None if (days is None or before is None) else before + datetime.timedelta(days=days)
    if (nd in (None, '')) != (want is None) or (want is not None and nd != want): ok = False; notes.append(('F42', nd, want))
    check('random case %d (subtotal %.2f, markup %s, days %s)' % (case, sub, mk, days), ok, notes)

# 4. prints on one page per sheet
out = os.path.join(work, 'pdf'); os.makedirs(out, exist_ok=True)
subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', out, src], capture_output=True, timeout=180)
info = subprocess.run(['pdfinfo', os.path.join(out, os.path.basename(src)[:-5] + '.pdf')], capture_output=True, text=True).stdout
check('PDF is 3 pages, one per sheet, US Letter', 'Pages:           3' in info and '612 x 792' in info)
txt = subprocess.run(['pdftotext', '-layout', os.path.join(out, os.path.basename(src)[:-5] + '.pdf'), '-'], capture_output=True, text=True).stdout
pages = txt.split('\f')
check('printed form has no side-panel text', 'How to use this form' not in pages[0] and 'hive10000' not in pages[0].lower() and 'hive10000' not in pages[1].lower())
check('printed example shows $51,140.00 and 10/16/2026', '$51,140.00' in pages[1] and '10/16/2026' in pages[1])
print('\nFAILED: %d' % len(fails), fails); sys.exit(1 if fails else 0)
