#!/usr/bin/env python3
"""Make the square Gumroad thumbnails, one JPEG per product, 1200 x 1200 px.

Gumroad's help page asks for thumbnails of at least 600 x 600 pixels and shows them in
customers' libraries, on Gumroad Discover and on the profile page. The same page says to
rename a file whose name contains # $ _ + & ; : or %, so the file names use hyphens only.

Run from a folder that holds the site's assets/ folder (the repo root works):
    python3 _source/make_gumroad_thumbs.py assets assets
First argument: folder with the product pictures (p-estimate.jpg and so on).
Second argument: folder to write gumroad-thumb-*.jpg into.
Needs Python Playwright with Chromium and the Inter font installed.

The pictures state the product name, the file type and the brand. They state no price,
so a price change never makes a thumbnail wrong.
"""
import base64, html, os, sys
from playwright.sync_api import sync_playwright

SRC, OUT = sys.argv[1], sys.argv[2]

MARK = '''<svg viewBox="0 0 240 240" width="92" height="92" aria-hidden="true"><defs>
<linearGradient id="gn" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#2C4C78"/><stop offset="1" stop-color="#1E3A5F"/></linearGradient>
<linearGradient id="ga" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#F6B21B"/><stop offset="1" stop-color="#D98E00"/></linearGradient></defs>
<polygon points="120,0 224,60 224,180 120,240 16,180 16,60" fill="url(#gn)"/>
<polygon points="86,70 110,84 110,112 86,126 62,112 62,84" fill="url(#ga)"/>
<polygon points="154,70 178,84 178,112 154,126 130,112 130,84" fill="url(#ga)"/>
<polygon points="86,114 110,128 110,156 86,170 62,156 62,128" fill="url(#ga)"/>
<polygon points="154,114 178,128 178,156 154,170 130,156 130,128" fill="url(#ga)"/>
<rect x="100" y="110" width="40" height="20" fill="url(#ga)"/>
<polygon points="120,0 224,60 224,180 120,240 16,180 16,60" fill="none" stroke="#5C7CA8" stroke-width="3"/></svg>'''

CSS = '''
*{box-sizing:border-box;margin:0;padding:0}
html,body{width:1200px;height:1200px;overflow:hidden}
body{font-family:Inter,Arial,sans-serif;color:#fff;background:linear-gradient(160deg,#1E3A5F 0%,#12263F 45%,#0A1628 100%);position:relative}
.hex{position:absolute;inset:0;color:rgba(255,255,255,.045)}
.pad{position:absolute;left:84px;right:84px;top:76px}
.brand{display:flex;align-items:center;gap:22px;font-weight:800;font-size:58px;letter-spacing:-.01em}
.brand b{color:#F6B21B;font-weight:800}
.kick{margin-top:92px;color:#F6B21B;font-weight:700;font-size:38px;letter-spacing:.16em;text-transform:uppercase}
h1{margin-top:22px;font-weight:800;letter-spacing:-.025em;line-height:1.03}
.shot{position:absolute;left:84px;top:var(--top);width:1400px;height:900px;background:#fff;border-radius:26px;padding:34px 0 0 34px;box-shadow:0 30px 80px rgba(0,0,0,.5);overflow:hidden}
.shot img{display:block;width:var(--w);height:auto}
.rows{position:absolute;left:84px;right:84px;bottom:76px;display:grid;gap:14px}
.rows div{background:#fff;color:#12263F;border-radius:18px;padding:0 30px;height:84px;display:flex;align-items:center;gap:22px;font-weight:700;font-size:46px;letter-spacing:-.01em}
.rows div i{flex:none;width:30px;height:30px;border-radius:7px;background:#F6B21B}
.chips{position:absolute;left:84px;right:60px;bottom:84px;display:flex;flex-wrap:wrap;gap:18px}
.chips span{border:3px solid rgba(255,255,255,.55);border-radius:999px;padding:14px 30px;font-weight:600;font-size:40px;color:#E8EEF6}
.rule{width:120px;height:10px;background:#F6B21B;border-radius:5px;margin-top:40px}
'''

HEX = '<svg class="hex" width="1200" height="1200" aria-hidden="true"><defs><pattern id="hx" width="56" height="97" patternUnits="userSpaceOnUse" patternTransform="scale(2.4)"><path d="M28 0 L56 16 L56 48 L28 64 L0 48 L0 16 Z M28 64 L56 80 L56 112 M28 64 L0 80 L0 112" fill="none" stroke="currentColor" stroke-width="1.2"/></pattern></defs><rect width="100%" height="100%" fill="url(#hx)"/></svg>'


def data_uri(name):
    return 'data:image/jpeg;base64,' + base64.b64encode(open(os.path.join(SRC, name), 'rb').read()).decode()


def page(kick, title_html, size, lower):
    return f'''<!doctype html><html><head><meta charset="utf-8"><style>{CSS}</style></head><body>{HEX}
<div class="pad"><div class="brand">{MARK}<span>HIVE<b>10000</b></span></div>
<div class="kick">{html.escape(kick)}</div><h1 style="font-size:{size}px">{title_html}</h1></div>{lower}</body></html>'''


def shot(img, top, w):
    return f'<div class="shot" style="--top:{top}px;--w:{w}px"><img src="{data_uri(img)}" alt=""></div>'


PACK = ''.join(f'<div><i></i>{html.escape(n)}</div>' for n in
               ['Estimate & Bid Sheet', 'Job Costing Tracker', 'Change Order Log + CO Form',
                'Invoice & Payment Tracker', 'Weekly Crew Schedule'])
CHAPTERS = ''.join(f'<span>{html.escape(n)}</span>' for n in
                   ['Estimates and bids', 'Winning the job', 'Change orders', 'Getting paid', 'Customers',
                    'Crew and hiring', 'Safety', 'Money and the office', 'Marketing', 'Working with AI well'])

# file name, kicker, title (line breaks set by hand), title size, lower block
THUMBS = [
    ('gumroad-thumb-estimate-bid-sheet', 'Excel workbook', 'Estimate &amp;<br>Bid Sheet', 136, shot('p-estimate.jpg', 690, 1500)),
    ('gumroad-thumb-job-costing-tracker', 'Excel workbook', 'Job Costing<br>Tracker', 136, shot('p-jobcost.jpg', 690, 1300)),
    ('gumroad-thumb-change-order-log', 'Excel workbook', 'Change Order Log<br>+ CO Form', 118, shot('p-changeorder.jpg', 660, 1500)),
    ('gumroad-thumb-invoice-payment-tracker', 'Excel workbook', 'Invoice &amp; Payment<br>Tracker', 106, shot('p-invoice.jpg', 640, 2100)),
    ('gumroad-thumb-crew-schedule', 'Excel workbook', 'Weekly Crew<br>Schedule', 136, shot('p-crew.jpg', 690, 2300)),
    ('gumroad-thumb-office-pack', '5 Excel workbooks', 'Contractor<br>Office Pack', 120, f'<div class="rows">{PACK}</div>'),
    ('gumroad-thumb-book-of-prompts', 'PDF, 100 prompts', 'The Contractor&rsquo;s<br>Book of Prompts', 116, f'<div class="chips">{CHAPTERS}</div>'),
]

with sync_playwright() as pw:
    br = pw.chromium.launch()
    pg = br.new_page(viewport={'width': 1200, 'height': 1200}, device_scale_factor=1)
    for name, kick, title, size, lower in THUMBS:
        pg.set_content(page(kick, title, size, lower), wait_until='load')
        pg.wait_for_timeout(200)
        pg.screenshot(path=os.path.join(OUT, name + '.jpg'), type='jpeg', quality=92, clip={'x': 0, 'y': 0, 'width': 1200, 'height': 1200})
        print('wrote', name + '.jpg')
    br.close()
