#!/usr/bin/env python3
"""Test AR_Aging_Report_Free.xlsx. Usage: python3 test_free_ar_aging.py <file.xlsx> <empty work folder> [built guide 7 page]
Needs openpyxl, LibreOffice (soffice), pdfinfo and pdftotext. Recalculates the workbook in LibreOffice and compares
every formula result with the expected values and with an independent calculation on random inputs. If the built
page of guide 7 (guides/ar-aging-report-for-subcontractors.html) is given, checks that the example's figures are on it."""
import sys, os, re, html, subprocess, random, datetime, zipfile
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_free_ar_aging import (EXAMPLE, EXAMPLE_LINES_EXPECTED, EXAMPLE_EXPECTED, EXAMPLE_EXPECTED_PCT, BUCKETS, BUCKET_COLS,
                                FIRST, LAST, TOT, ASOF, TOGGLE, CHECK, PRODUCT_URL, GUIDE_URL, PAGE_URL)
src, work = sys.argv[1], sys.argv[2]
guide = sys.argv[3] if len(sys.argv) > 3 else None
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
def q2(x): return x.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
def r2(x): return q2(abs(x)) * (-1 if x < 0 else 1)          # round the size, keep the sign: halves away from zero, as ROUND does
def asdate(v): return v.date() if isinstance(v, datetime.datetime) else v
def empty(v): return v in (None, '')
def money(x): return '${:,.2f}'.format(x)
ROWS = range(FIRST, LAST + 1)
def bucket_of(days): return 0 if days == 0 else 1 if days <= 30 else 2 if days <= 60 else 3 if days <= 90 else 4
def age(line, asof):
    """Independent calculation for one line: (due, retainage held, balance, days or None, bucket index or None)."""
    no, client, date, terms, gross, ret, paid = line[:7]
    due = None if date is None else date + datetime.timedelta(days=terms or 0)
    if gross is None: return due, None, None, None, None
    held = r2(D(gross) * D(ret or 0)); bal = r2(D(gross) - held - D(paid or 0))
    if asof is None or date is None or bal == 0: return due, held, bal, None, None
    days = max(0, (asof - due).days)
    return due, held, bal, days, bucket_of(days)

# 1. structure of the file as built
wb = openpyxl.load_workbook(src)
check('sheet names', wb.sheetnames == ['Aging Report', 'Example', 'Read Me'], wb.sheetnames)
check('no macros', not any('vba' in x.lower() for x in zipfile.ZipFile(src).namelist()))
check('creator', wb.properties.creator == 'Hive10000', wb.properties.creator)
FORMULAS = ['%s%d' % (c, r) for r in ROWS for c in 'HIJK' + BUCKET_COLS] + ['%s%d' % (c, TOT) for c in 'EGIJ' + BUCKET_COLS] + ['E29', 'E30', 'F30', 'E31', 'F31', 'E32', CHECK]
INPUTS = ['A1', ASOF, TOGGLE] + ['%s%d' % (c, r) for r in ROWS for c in 'ABCDEFGR']
for name in ('Aging Report', 'Example'):
    ws = wb[name]
    check(name + ' protected', ws.protection.sheet is True)
    check(name + ' print area A1:P32', ws.print_area in ("'%s'!$A$1:$P$32" % name, '$A$1:$P$32', 'A1:P32'), ws.print_area)
    check(name + ' landscape, fit to one page', ws.page_setup.orientation == 'landscape' and ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1 and ws.sheet_properties.pageSetUpPr.fitToPage)
    check(name + ' formula cells locked', all(ws[c].protection.locked and str(ws[c].value).startswith('=') for c in FORMULAS), [c for c in FORMULAS if not (ws[c].protection.locked and str(ws[c].value).startswith('='))])
    check(name + ' input cells unlocked', all(not ws[c].protection.locked for c in INPUTS), [c for c in INPUTS if ws[c].protection.locked])
    unlocked_formula = [c.coordinate for row in ws.iter_rows() for c in row if c.protection.locked is False and str(c.value or '').startswith('=')]
    check(name + ' no formula in an unlocked cell', not unlocked_formula, unlocked_formula)
    links = [c.hyperlink.target for row in ws.iter_rows() for c in row if c.hyperlink]
    check(name + ' one link, to the paid workbook page', links == [PRODUCT_URL], links)
    check(name + ' bucket headings', [ws['%s5' % c].value for c in BUCKET_COLS] == BUCKETS == ['Current', '1-30', '31-60', '61-90', '90+'])
    check(name + ' 20 invoice lines', len(ROWS) == 20 and str(ws['E%d' % TOT].value) == '=SUM(E%d:E%d)' % (FIRST, LAST))
check('blank report has no line data and no as-of date', all(wb['Aging Report']['%s%d' % (c, r)].value is None for r in ROWS for c in 'ABCDEFGR') and wb['Aging Report'][ASOF].value is None)
rm = wb['Read Me']; text = ' '.join(str(c.value) for row in rm.iter_rows() for c in row if c.value)
check('Read Me AI line', 'Built with the assistance of AI tools and reviewed for formula accuracy' in text)
check('Read Me not-advice line', 'Not accounting, legal or tax advice' in text)
check('Read Me links', [c.hyperlink.target for row in rm.iter_rows() for c in row if c.hyperlink] == [PRODUCT_URL, GUIDE_URL, PAGE_URL])
alltext = ' '.join(str(c.value) for ws in wb for row in ws.iter_rows() for c in row if c.value)
check('no em or en dash', '\u2014' not in alltext and '\u2013' not in alltext)
check('no owner name, no "built by"', all(w not in alltext for w in ('Burkhardt', 'Steve', 'Coach')) and 'built by' not in alltext.lower())
check('no price of a Hive10000 product in the file', '$19' not in alltext and '$59' not in alltext and '$29' not in alltext)
check('the word fictional is on the Example sheet and in the Read Me', 'fictional' in str(wb['Example']['A1'].value) and 'fictional' in text)

# 2. the example data gives guide 7's figures (independent arithmetic, no spreadsheet)
asof = EXAMPLE['asof']; calc = [age(l, asof) for l in EXAMPLE['lines']]
for l, c, e in zip(EXAMPLE['lines'], calc, EXAMPLE_LINES_EXPECTED):
    check('example invoice %s: due %s, held %.2f, balance %.2f, %d days, column %s' % (l[0], e[0], e[1], e[2], e[3], e[4]),
          c[0] == e[0] and c[1] == D(e[1]) and c[2] == D(e[2]) and c[3] == e[3] and BUCKET_COLS[c[4]] == e[4], c)
bt = [sum((c[2] for c in calc if c[4] == i), Decimal(0)) for i in range(5)]
tot_open = sum(c[2] for c in calc)
G7 = dict(gross='74275.00', held='4637.50', paid='7000.00', open='62637.50', b=['21122.50', '21590.00', '9915.00', '3850.00', '6160.00'], pastdue='41515.00', over60='10010.00')
check('example totals: gross, retainage held, payments, open', sum(D(l[4]) for l in EXAMPLE['lines']) == D(G7['gross']) and sum(c[1] for c in calc) == D(G7['held']) and sum(D(l[6] or 0) for l in EXAMPLE['lines']) == D(G7['paid']) and tot_open == D(G7['open']))
check('example bucket totals', bt == [D(x) for x in G7['b']], bt)
check('example past due $41,515.00 (66.3%) and over 60 days $10,010.00 (16.0%)', sum(bt[1:]) == D(G7['pastdue']) and bt[3] + bt[4] == D(G7['over60']) and round(float(sum(bt[1:]) / tot_open) * 100, 1) == 66.3 and round(float((bt[3] + bt[4]) / tot_open) * 100, 1) == 16.0)
check('expected constants in the build script agree with this arithmetic', all(D(EXAMPLE_EXPECTED[k]) == v for k, v in (('E26', D(G7['gross'])), ('I26', D(G7['held'])), ('G26', D(G7['paid'])), ('J26', tot_open), ('E29', tot_open), ('E30', sum(bt[1:])), ('E31', bt[3] + bt[4]), ('E32', D(G7['held'])))) and [D(EXAMPLE_EXPECTED['%s26' % c]) for c in BUCKET_COLS] == bt)
if guide:
    g = html.unescape(re.sub(r'<[^>]+>', ' ', open(guide, encoding='utf-8').read()))
    want = [money(D(l[4])) for l in EXAMPLE['lines']] + [money(c[2]) for c in calc] + [money(x) for x in bt] + [money(D(G7[k])) for k in ('gross', 'held', 'paid', 'open', 'pastdue', 'over60')] + ['66.3%', '16.0%', '103 days', '78 days', '53 days', '21 days', '40 days', '12 days']
    missing = [w for w in want if w not in g]
    check('every example figure (%d of them) is on the built guide 7 page' % len(want), not missing, missing)
    check('guide 7 gives the same as-of date, clients and invoice numbers', 'November 30' in g and all(l[0] in g and l[1] in g for l in EXAMPLE['lines']))

# 3. recalculated values: blank report and example
rc = recalc(src, 'r0'); b = rc['Aging Report']; e = rc['Example']
check('blank report totals are zero', [b['%s%d' % (c, TOT)].value for c in 'EGIJ' + BUCKET_COLS] == [0] * 9 and [b[c].value for c in ('E29', 'E30', 'E31', 'E32', CHECK)] == [0] * 5)
check('blank report line cells and shares are empty', all(empty(b['%s%d' % (c, r)].value) for r in ROWS for c in 'HIJK' + BUCKET_COLS) and empty(b['F30'].value) and empty(b['F31'].value))
errs = [(ws.title, c.coordinate, c.value) for ws in rc for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('#')]
check('no error values anywhere', not errs, errs)
for i, (due, held, bal, days, col) in enumerate(EXAMPLE_LINES_EXPECTED):
    r = FIRST + i
    got = (asdate(e['H%d' % r].value), e['I%d' % r].value, e['J%d' % r].value, e['K%d' % r].value)
    inb = [c for c in BUCKET_COLS if not empty(e['%s%d' % (c, r)].value)]
    check('example row %d: due date, retainage held, balance, days, column %s' % (r, col), got[0] == due and abs(got[1] - held) < 0.005 and abs(got[2] - bal) < 0.005 and got[3] == days and inb == [col] and abs(e['%s%d' % (col, r)].value - bal) < 0.005, (got, inb))
check('example rows 9 to 20 are empty', all(empty(e['%s%d' % (c, r)].value) for r in range(FIRST + 8, LAST + 1) for c in 'HIJK' + BUCKET_COLS))
for k, v in EXAMPLE_EXPECTED.items():
    check('example %s = %s' % (k, v), e[k].value is not None and abs(e[k].value - v) < 0.005, e[k].value)
for k, v in EXAMPLE_EXPECTED_PCT.items():
    check('example %s = %.1f%%' % (k, v), e[k].value is not None and round(e[k].value * 100, 1) == v, e[k].value)

# 4. random cases against the independent calculation
random.seed(20261217)
BASE = datetime.date(2026, 11, 30)
for case in range(32):
    w = openpyxl.load_workbook(src); ws = w['Aging Report']; lines = {}
    asof = None if case == 2 else random.choice([BASE, datetime.date(2027, 1, 4), datetime.date(2028, 2, 29), datetime.date(2026, 12, 17)])
    edge = [0, 1, 30, 31, 60, 61, 90, 91, -1, 365, 29, 59, 89, 92, 2, 45, 75, 120, -30, 15]      # days past due wanted on each row in case 1
    for i, r in enumerate(ROWS):
        mode = random.choice(['full', 'full', 'full', 'blank', 'noterms', 'paid', 'overpaid', 'credit', 'nodate', 'nogross'])
        if case == 0: mode = 'blank'
        if case == 1: mode = 'full'
        if mode == 'blank': lines[r] = (None,) * 7; continue
        terms = None if mode == 'noterms' else random.choice([0, 7, 10, 15, 30, 45, 60, 90])
        if case == 1: date = (asof or BASE) - datetime.timedelta(days=edge[i] + (terms or 0))
        else: date = None if mode == 'nodate' else (asof or BASE) - datetime.timedelta(days=random.randint(-20, 200))
        gross = None if mode == 'nogross' else round(random.uniform(50, 90000), 2) * (-1 if mode == 'credit' else 1)
        ret = random.choice([None, None, 0, 0.05, 0.10, 0.075, 0.025])
        if gross is None: paid = random.choice([None, 100.00])
        else:
            net = r2(D(gross) - r2(D(gross) * D(ret or 0)))
            paid = float(net) if mode == 'paid' else float(net + D('125.50')) if mode == 'overpaid' else random.choice([None, None, 0, round(float(net) * random.uniform(0.05, 0.95), 2)])
        lines[r] = ('INV%d' % r, 'Client %d' % (i % 4), date, terms, gross, ret, paid)
        for col, v in zip('ABCDEFG', lines[r]): ws['%s%d' % (col, r)] = v
    ws[ASOF] = asof
    p = os.path.join(work, 'case%02d.xlsx' % case); w.save(p); g = recalc(p, 'c%02d' % case)['Aging Report']
    notes = []; T = dict(E=Decimal(0), G=Decimal(0), I=Decimal(0), J=Decimal(0)); B = [Decimal(0)] * 5
    def near(c, x):
        v = g[c].value
        if empty(v) or abs(v - float(x)) >= 0.005: notes.append((c, v, float(x)))
    for r in ROWS:
        l = lines[r]; due, held, bal, days, bk = age(l, asof)
        T['E'] += D(l[4] or 0); T['G'] += D(l[6] or 0)
        gd = asdate(g['H%d' % r].value)
        if (due is None) != empty(gd) or (due is not None and gd != due): notes.append(('H%d' % r, gd, due))
        if held is None:
            if not (empty(g['I%d' % r].value) and empty(g['J%d' % r].value)): notes.append(('I/J%d not empty' % r, g['I%d' % r].value))
        else:
            near('I%d' % r, held); near('J%d' % r, bal); T['I'] += held; T['J'] += bal
        gk = g['K%d' % r].value
        if (days is None) != empty(gk) or (days is not None and gk != days): notes.append(('K%d' % r, gk, days))
        for j, c in enumerate(BUCKET_COLS):
            v = g['%s%d' % (c, r)].value
            if bk == j:
                near('%s%d' % (c, r), bal); B[j] += bal
            elif not empty(v): notes.append(('%s%d should be empty' % (c, r), v))
    for c in 'EGIJ': near('%s%d' % (c, TOT), T[c])
    for j, c in enumerate(BUCKET_COLS): near('%s%d' % (c, TOT), B[j])
    near('E29', T['J']); near('E30', sum(B[1:])); near('E31', B[3] + B[4]); near('E32', T['I']); near(CHECK, T['J'] - sum(B))
    for c, x in (('F30', sum(B[1:])), ('F31', B[3] + B[4])):
        v = g[c].value
        if T['J'] == 0:
            if not empty(v): notes.append((c, v, 'empty'))
        elif empty(v) or abs(v - float(x / T['J'])) > 1e-9: notes.append((c, v, float(x / T['J'])))
    check('random case %d (as of %s, open %.2f, past due %.2f)' % (case, asof, T['J'], sum(B[1:])), not notes, notes[:6])

# 5. prints on one page per sheet
out = os.path.join(work, 'pdf'); os.makedirs(out, exist_ok=True)
subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', out, src], capture_output=True, timeout=180)
pdf = os.path.join(out, os.path.basename(src)[:-5] + '.pdf')
info = subprocess.run(['pdfinfo', '-f', '1', '-l', '3', pdf], capture_output=True, text=True).stdout
sizes = re.findall(r'Page\s+(\d) size:\s+([\d.]+) x ([\d.]+)', info)
check('PDF is 3 pages, one per sheet; the two reports are US Letter landscape', 'Pages:           3' in info and [(s[1], s[2]) for s in sizes[:2]] == [('792', '612')] * 2, info)
pages = subprocess.run(['pdftotext', '-layout', pdf, '-'], capture_output=True, text=True).stdout.split('\f')
for i in (0, 1):
    low = pages[i].lower()
    check('printed page %d has no side-panel text, no call note and no site address' % (i + 1), all(x not in low for x in ('how to use this report', 'hive10000', 'call notes', 'does not print', 'should be $0.00', 'last day of work', 'partial payment')))
check('printed example shows every invoice, the totals and the summary', all(l[0] in pages[1] for l in EXAMPLE['lines']) and all(x in pages[1] for x in ('11/30/2026', '$74,275.00', '$62,637.50', '$21,122.50', '$21,590.00', '$9,915.00', '$3,850.00', '$6,160.00', '$41,515.00', '66.3%', '$10,010.00', '16.0%', '$4,637.50')))
flat = re.sub(r'\s+', ' ', pages[0])
check('printed blank report has every label', all(x in flat for x in ('AR AGING REPORT', 'As of', 'Invoice no.', 'Client', 'Invoice date', 'Gross amount', 'Due date', 'Balance', 'Current', '1-30', '31-60', '61-90', '90+', 'Totals', 'Summary', 'Total open', 'Past due, 1 day or more', 'More than 60 days past due', 'Retainage held')), flat[:300])
print('\nCHECKS: %d  FAILED: %d' % (n[0], len(fails)), fails); sys.exit(1 if fails else 0)
