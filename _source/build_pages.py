#!/usr/bin/env python3
"""Build the multi-page Hive10000 site into ./dist : index.html, one page per product, guides, free download pages, robots.txt, sitemap.xml, assets/, downloads/."""
import re, os, shutil, json, html, datetime, base64
HERE=os.path.dirname(os.path.abspath(__file__)); DIST=os.path.join(HERE,'dist')
src=open(os.path.join(HERE,'src.html'),encoding='utf-8').read()
TODAY=datetime.date.today().isoformat()
shutil.rmtree(DIST,ignore_errors=True); os.makedirs(os.path.join(DIST,'assets'))
for f in os.listdir(os.path.join(HERE,'assets')): shutil.copy(os.path.join(HERE,'assets',f),os.path.join(DIST,'assets',f))
shutil.copy(os.path.join(HERE,'prompts-sample.pdf'),os.path.join(DIST,'prompts-sample.pdf'))
if os.path.isdir(os.path.join(HERE,'downloads')): shutil.copytree(os.path.join(HERE,'downloads'),os.path.join(DIST,'downloads'))  # free files, served at /downloads/

def inline(s): # the home page loads its pictures from /assets/, the same files the product pages use. Until 2026-12-09 they were stored inside the page as base64 text, which made index.html a 780 KB file.
    def one(m):
        assert os.path.isfile(os.path.join(HERE,'assets',m.group(1)+'.jpg')),m.group(1)
        return '/assets/'+m.group(1)+'.jpg'
    return re.sub(r"\{\{IMG:([\w-]+)\}\}",one,s)

style=re.search(r'<style>.*?</style>',src,re.S).group(0)
sprite=re.search(r'<body>\s*(.*?)<header class="nav">',src,re.S).group(1)
header=re.search(r'<header class="nav">.*?</header>',src,re.S).group(0)
footer=re.search(r'<footer>.*?</footer>',src,re.S).group(0)
fonts=''.join(re.findall(r'<link rel="preconnect"[^>]*>\n?|<link href="https://fonts[^>]*>\n?',src))
icon=re.search(r'<link rel="icon"[^>]*>',src).group(0)
# nav/footer anchors must point back to the home page from sub-pages
def rehome(s): return re.sub(r'href="#(\w+)"',r'href="/#\1"',s)
header_p=rehome(header); footer_p=rehome(footer)

PRODUCTS=[
 dict(slug='estimate-bid-sheet-template',gum='rlfmhv',img='p-estimate',price=19,kind='xlsx',
      h1='Contractor Estimate and Bid Sheet Template for Excel',
      title='Contractor Estimate & Bid Sheet Template (Excel) | Hive10000',
      desc='Excel estimate and bid sheet for small trades contractors: materials, labor with burden, equipment and subs, markup, overhead and profit, plus a printable one-page client estimate. $19, no subscription.'),
 dict(slug='job-costing-tracker-template',gum='hzhpaf',img='p-jobcost',price=19,kind='xlsx',
      h1='Job Costing Tracker Template for Contractors (Excel)',
      title='Job Costing Tracker Template for Contractors (Excel) | Hive10000',
      desc='Excel job costing tracker: estimate vs actual by category, cost log, projected cost at completion and a jobs dashboard that flags over-budget work. $19, no subscription.'),
 dict(slug='change-order-log-template',gum='oavzfx',img='p-changeorder',price=19,kind='xlsx',
      h1='Change Order Log and Printable Change Order Form (Excel)',
      title='Change Order Log Template + Printable CO Form (Excel) | Hive10000',
      desc='Excel change order log for contractors: numbered COs, status, cost and schedule impact, running approved totals per job, and a signature-ready one-page change order form. $19.'),
 dict(slug='invoice-payment-tracker-template',gum='fhhice',img='p-invoice',price=19,kind='xlsx',
      h1='Invoice and Payment Tracker with AR Aging for Contractors (Excel)',
      title='Contractor Invoice & Payment Tracker with AR Aging (Excel) | Hive10000',
      desc='Excel invoice and payment tracker for contractors: aging buckets, days past due, retainage, an editable lien-notice reminder and an AR summary by client. $19, no subscription.'),
 dict(slug='crew-schedule-template',gum='vzowr',img='p-crew',price=19,kind='xlsx',
      h1='Weekly Crew Schedule Template with Job Codes and Overtime Flags (Excel)',
      title='Weekly Crew Schedule Template with Overtime Flags (Excel) | Hive10000',
      desc='Excel weekly crew schedule for contractors: job code dropdowns, hours per day, regular vs overtime split, overtime flags and hours rolled up by job. $19, no subscription.'),
]
cards=re.findall(r'<article class="card rv[^"]*">.*?</article>',src,re.S)
assert len(cards)==5
# Guides (how-to articles). Each file in articles/ starts with a <!--META {json} META--> block, then the body HTML.
# A <!--SOURCES--> line in the body marks where the sources list starts.
ARTICLES=[]
ADIR=os.path.join(HERE,'articles')
if os.path.isdir(ADIR):
    for f in sorted(os.listdir(ADIR)):
        if not f.endswith('.html'): continue
        raw=open(os.path.join(ADIR,f),encoding='utf-8').read()
        m=re.match(r'\s*<!--META\s*(\{.*?\})\s*META-->\s*',raw,re.S); assert m,f
        a=json.loads(m.group(1)); a['body']=raw[m.end():].strip()
        for k in ('order','slug','kicker','h1','title','desc','card','date','product','cta'): assert k in a,(f,k)
        assert a['body'].count('<!--SOURCES-->')==1,f
        ARTICLES.append(a)
    ARTICLES.sort(key=lambda a:a['order'])
    os.makedirs(os.path.join(DIST,'guides'))
# Free downloads. Each file in free/ starts with a META block like an article. The body has three parts:
# intro (beside the picture), then <!--BODY-->, then the main text, then <!--SOURCES--> and the sources list.
# The file itself lives in downloads/ and its picture in assets/. The product field names the paid workbook it leads to.
# Two optional META fields: fine (the third line under the download button; default "Prints on one US Letter page") and noun (the word after "This" in the notice at the foot of the page; default "form").
FREE=[]
FDIR=os.path.join(HERE,'free')
if os.path.isdir(FDIR):
    for f in sorted(os.listdir(FDIR)):
        if not f.endswith('.html'): continue
        raw=open(os.path.join(FDIR,f),encoding='utf-8').read()
        m=re.match(r'\s*<!--META\s*(\{.*?\})\s*META-->\s*',raw,re.S); assert m,f
        x=json.loads(m.group(1)); x['body']=raw[m.end():].strip()
        for k in ('order','slug','kicker','h1','title','desc','card','date','product','file','fileline','img','imgw','imgh','alt','cta'): assert k in x,(f,k)
        assert x['body'].count('<!--BODY-->')==1 and x['body'].count('<!--SOURCES-->')==1,f
        assert os.path.isfile(os.path.join(HERE,'downloads',x['file'])),x['file']
        assert os.path.isfile(os.path.join(HERE,'assets',x['img']+'.jpg')),x['img']
        FREE.append(x)
    FREE.sort(key=lambda x:x['order'])
def guide_links(arts): return ''.join(f'<a href="/guides/{a["slug"]}.html">{html.escape(a["h1"])}<span>Guide</span></a>' for a in arts)
def card_parts(c):
    name=re.search(r'<h3>(.*?)</h3>',c).group(1)
    fname=re.search(r'<div class="file">(.*?)</div>',c).group(1)
    alt=re.search(r'alt="(.*?)"',c).group(1); w,h=re.search(r'width="(\d+)" height="(\d+)"',c).groups()
    inside=re.search(r'<div class="in">(.*?)</div>\s*</details>',c,re.S).group(1).strip()
    return name,fname,alt,w,h,inside
faq_edit=re.search(r'<summary>What can I edit in the workbooks\?</summary>\s*<div class="a">(.*?)</div>',src,re.S).group(1)
faq_fmt=re.search(r'<summary>What file format do I get\?</summary>\s*<div class="a">(.*?)</div>',src,re.S).group(1)
faq_gs=re.search(r'<summary>Does it work in Google Sheets\?</summary>\s*<div class="a">(.*?)</div>',src,re.S).group(1)
faq_ref=re.search(r'<summary>What is your refund policy\?</summary>\s*<div class="a">(.*?)</div>',src,re.S).group(1)
EXTRA_CSS='''<style>
.pp{padding:clamp(28px,5vw,64px) 0}
.pp .crumb{font-size:14px;color:var(--ink-3);margin-bottom:18px}.pp .crumb a{color:var(--navy-700);font-weight:600;text-decoration:none}
.pp-grid{display:grid;grid-template-columns:1.15fr 1fr;gap:clamp(24px,4vw,56px);align-items:start}
@media (max-width:900px){.pp-grid{grid-template-columns:1fr}}
.pp h1{font-size:clamp(28px,4vw,44px);letter-spacing:-.02em;line-height:1.08}
.pp .file{margin-top:10px;font-family:ui-monospace,Menlo,Consolas,monospace;font-size:13px;color:var(--ink-3)}
.pp .shotbig{border:1px solid var(--line);border-radius:var(--radius);overflow:hidden;background:#E9ECF1;box-shadow:var(--shadow-md)}
.pp .shotbig img{display:block;width:100%;height:auto}
.pp .copy{margin-top:22px;color:var(--ink-2);font-size:16.5px}.pp .copy p+ul,.pp .copy p+p{margin-top:14px}
.pp .copy ul{display:grid;gap:9px;padding-left:22px;list-style:disc}.pp .copy li::marker{color:var(--amber-600)}
.pp .buybox{margin-top:24px;display:flex;flex-wrap:wrap;align-items:center;gap:16px 22px;padding:20px;border:1px solid var(--line);border-radius:var(--radius);background:var(--white)}
.pp .buybox .price b{font-size:34px}
.pp .fine{margin-top:16px}
.pp h2{font-size:22px;margin:38px 0 6px}
.pp .others{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;margin-top:14px}
.pp .others a{display:block;padding:14px 16px;border:1px solid var(--line);border-radius:12px;background:var(--white);text-decoration:none;color:var(--ink);font-weight:700;font-size:15px}
.pp .others a span{display:block;font-weight:500;color:var(--ink-3);font-size:13px;margin-top:3px}
.rv{opacity:1!important;transform:none!important}
</style>'''
def page(p,c):
    name,fname,alt,w,h,inside=card_parts(c); url=f"https://hive10000.com/{p['slug']}.html"; buy=f"https://hive10000.gumroad.com/l/{p['gum']}"
    ld={"@context":"https://schema.org","@type":"Product","name":p['h1'],"description":p['desc'],"image":f"https://hive10000.com/assets/{p['img']}.jpg","brand":{"@type":"Brand","name":"Hive10000"},
        "offers":{"@type":"Offer","price":f"{p['price']}.00","priceCurrency":"USD","availability":"https://schema.org/InStock","url":buy}}
    others=''.join(f'<a href="/{o["slug"]}.html">{card_parts(cards[i])[0]}<span>${o["price"]}, Excel</span></a>' for i,o in enumerate(PRODUCTS) if o is not p)
    others+='<a href="/contractor-book-of-prompts.html">The Contractor\'s Book of Prompts<span>$29, PDF</span></a><a href="/#templates">Contractor Office Pack<span>$59, all five workbooks</span></a>'
    rel=[a for a in ARTICLES if a['product']==p['slug']]
    guides=f'<h2>Guides</h2><div class="others">{guide_links(rel)}</div>\n' if rel else ''
    return f'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(p['title'])}</title>
<meta name="description" content="{html.escape(p['desc'])}">
<link rel="canonical" href="{url}">
<meta property="og:type" content="product"><meta property="og:site_name" content="Hive10000"><meta property="og:title" content="{html.escape(p['h1'])}"><meta property="og:description" content="{html.escape(p['desc'])}"><meta property="og:url" content="{url}"><meta property="og:image" content="https://hive10000.com/assets/{p['img']}.jpg">
<meta name="twitter:card" content="summary_large_image"><meta name="theme-color" content="#12263F">
{icon}
{fonts}<script type="application/ld+json">{json.dumps(ld)}</script>
{style}
{EXTRA_CSS}
</head><body>
{sprite}{header_p}
<main><section class="pp"><div class="wrap">
<div class="crumb"><a href="/">Hive10000</a> / <a href="/#templates">Templates</a> / {name}</div>
<div class="pp-grid">
<div><div class="shotbig"><img src="/assets/{p['img']}.jpg" width="{w}" height="{h}" alt="{alt}"></div></div>
<div>
<h1>{html.escape(p['h1'])}</h1>
<div class="file">{fname}</div>
<div class="buybox"><div class="price"><b>${p['price']}</b><span>one-time</span></div><a class="btn btn-navy" href="{buy}">Buy now <svg aria-hidden="true"><use href="#arr"/></svg></a></div>
<ul class="fine"><li><svg aria-hidden="true"><use href="#chk"/></svg>Instant download from Gumroad</li><li><svg aria-hidden="true"><use href="#chk"/></svg>Excel, LibreOffice, Google Sheets</li><li><svg aria-hidden="true"><use href="#chk"/></svg>Refund within 7 days</li></ul>
<div class="copy">{inside}</div>
</div></div>
<h2>Questions</h2>
<div class="faq-list">
<details><summary>What can I edit?</summary><div class="a">{faq_edit}</div></details>
<details><summary>What file format do I get?</summary><div class="a">{faq_fmt}</div></details>
<details><summary>Does it work in Google Sheets?</summary><div class="a">{faq_gs}</div></details>
<details><summary>What is the refund policy?</summary><div class="a">{faq_ref}</div></details>
</div>
<p style="margin-top:18px;color:var(--ink-3);font-size:14px">Built with the assistance of AI tools and reviewed for formula accuracy. Sample data is fictional. Licensed to the purchaser's business; no resale. Not accounting, legal or tax advice.</p>
{guides}<h2>More from Hive10000</h2><div class="others">{others}</div>
</div></section></main>
{footer_p}
</body></html>'''
urls=['https://hive10000.com/']
for p,c in zip(PRODUCTS,cards):
    open(os.path.join(DIST,p['slug']+'.html'),'w',encoding='utf-8').write(page(p,c)); urls.append(f"https://hive10000.com/{p['slug']}.html")
# prompt book page
pb=re.search(r'<article class="pb rv".*?</article>',src,re.S).group(0)
pb_p=re.search(r'<h3 id="pb-h">.*?</h3>\s*<p>(.*?)</p>',pb,re.S).group(1)
faq_pb=re.search(r"<summary>What is The Contractor's Book of Prompts\?</summary>\s*<div class=\"a\">(.*?)</div>",src,re.S).group(1)
P=dict(title="The Contractor's Book of Prompts: 100 AI Prompts for Trades Businesses (PDF) | Hive10000",h1="The Contractor's Book of Prompts: 100 Copy-and-Paste AI Prompts for Trades Businesses",
  desc="100 copy-and-paste AI prompts for contractors: scopes, exclusions, change orders, payment reminders, job ads, toolbox talks and marketing copy. 201-page PDF, works in ChatGPT, Claude, Gemini or Copilot. $29.")
url="https://hive10000.com/contractor-book-of-prompts.html"; buy="https://hive10000.gumroad.com/l/zjwjvk"
ld={"@context":"https://schema.org","@type":"Product","name":P['h1'],"description":P['desc'],"image":"https://hive10000.com/assets/p-prompts.jpg","brand":{"@type":"Brand","name":"Hive10000"},"offers":{"@type":"Offer","price":"29.00","priceCurrency":"USD","availability":"https://schema.org/InStock","url":buy}}
chapters=["Estimates and bids","Winning the job","Change orders","Getting paid","Customers","Crew and hiring","Safety","Money and the office","Marketing","Working with AI well"]
others=''.join(f'<a href="/{o["slug"]}.html">{card_parts(cards[i])[0]}<span>${o["price"]}, Excel</span></a>' for i,o in enumerate(PRODUCTS))
open(os.path.join(DIST,'contractor-book-of-prompts.html'),'w',encoding='utf-8').write(f'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(P['title'])}</title><meta name="description" content="{html.escape(P['desc'])}"><link rel="canonical" href="{url}">
<meta property="og:type" content="product"><meta property="og:site_name" content="Hive10000"><meta property="og:title" content="{html.escape(P['h1'])}"><meta property="og:description" content="{html.escape(P['desc'])}"><meta property="og:url" content="{url}"><meta property="og:image" content="https://hive10000.com/assets/p-prompts.jpg">
<meta name="twitter:card" content="summary_large_image"><meta name="theme-color" content="#12263F">
{icon}
{fonts}<script type="application/ld+json">{json.dumps(ld)}</script>
{style}
{EXTRA_CSS}
</head><body>
{sprite}{header_p}
<main><section class="pp"><div class="wrap">
<div class="crumb"><a href="/">Hive10000</a> / The Contractor's Book of Prompts</div>
<div class="pp-grid">
<div><div class="shotbig"><img src="/assets/p-prompts.jpg" width="1280" height="720" alt="Cover of The Contractor's Book of Prompts, a 201-page PDF of 100 copy-and-paste AI prompts for trades businesses"></div></div>
<div>
<h1>{html.escape(P['h1'])}</h1>
<div class="file">PDF, 201 pages, US Letter</div>
<div class="buybox"><div class="price"><b>$29</b><span>one-time, PDF</span></div><a class="btn btn-navy" href="{buy}">Buy now <svg aria-hidden="true"><use href="#arr"/></svg></a><a href="/prompts-sample.pdf" style="color:var(--navy-700);font-weight:700;font-size:14.5px">Read a free sample (PDF)</a></div>
<ul class="fine"><li><svg aria-hidden="true"><use href="#chk"/></svg>Instant download from Gumroad</li><li><svg aria-hidden="true"><use href="#chk"/></svg>Works in ChatGPT, Claude, Gemini or Copilot</li><li><svg aria-hidden="true"><use href="#chk"/></svg>Refund within 7 days</li></ul>
<div class="copy"><p>{pb_p}</p><p>Every prompt sets the AI's role, format and limits, with bracket fields for your details, a worked example from a fictional job and a "Watch for" note on what to verify before it goes out. The lien, employment, safety and money prompts produce drafts for your review and tell you to check your own state's rule.</p>
<p><strong>Ten chapters, ten prompts each:</strong></p><ul>{''.join('<li>'+c+'</li>' for c in chapters)}</ul></div>
</div></div>
<h2>Questions</h2><div class="faq-list">
<details><summary>What is it, exactly?</summary><div class="a">{faq_pb}</div></details>
<details><summary>What is the refund policy?</summary><div class="a">{faq_ref}</div></details></div>
<p style="margin-top:18px;color:var(--ink-3);font-size:14px">These prompts and examples were created with the assistance of AI tools and reviewed by a human. Licensed to one business. Nothing in the book is legal, tax or accounting advice.</p>
<h2>Excel templates from Hive10000</h2><div class="others">{others}<a href="/#templates">Contractor Office Pack<span>$59, all five workbooks</span></a></div>
</div></section></main>
{footer_p}
</body></html>''')
urls.append(url)
# guides: one page per article, plus an index page at /guides/
ARTICLE_CSS='''<style>
.art{padding:clamp(28px,5vw,64px) 0}
.art .col{max-width:780px}
.art .crumb{font-size:14px;color:var(--ink-3);margin-bottom:18px}.art .crumb a{color:var(--navy-700);font-weight:600;text-decoration:none}
.art h1{font-size:clamp(29px,4.2vw,44px);letter-spacing:-.02em;line-height:1.1;margin-top:12px}
.art .meta{font-size:14px;color:var(--ink-3);margin-top:14px}
.art .body{margin-top:22px;color:var(--ink-2);font-size:17px;line-height:1.65}
.art .body p{margin-top:16px}
.art .body h2{font-size:clamp(22px,2.6vw,27px);color:var(--ink);margin-top:42px;line-height:1.2}
.art .body h3{font-size:19px;color:var(--ink);margin-top:28px;line-height:1.25;letter-spacing:-.01em}
.art .body ul,.art .body ol{margin-top:14px;padding-left:24px;display:grid;gap:9px}
.art .body ul{list-style:disc}.art .body ol{list-style:decimal}
.art .body li::marker{color:var(--amber-700);font-weight:700}
.art .body a{color:var(--navy-700);font-weight:600;text-underline-offset:3px;overflow-wrap:anywhere}
.art .body strong{color:var(--ink)}
.art .tbl{overflow-x:auto;margin-top:18px;border:1px solid var(--line);border-radius:12px;background:var(--white)}
.art table{border-collapse:collapse;width:100%;font-size:15px;line-height:1.45}
.art table.wide{min-width:760px}
.art .swipe{display:none}
@media (max-width:820px){.art .swipe{display:block;font-size:13px;color:var(--ink-3);margin-top:8px}}
.art th,.art td{padding:10px 14px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
.art tbody tr:last-child td{border-bottom:0}
.art thead th{background:var(--navy-800);color:var(--white);font-size:13px;font-weight:700;letter-spacing:.01em}
.art .n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
@media (max-width:480px){.art th,.art td{padding:9px 8px}.art thead th.n{white-space:normal}}
.art tr.tot td{font-weight:800;color:var(--ink);background:var(--paper)}
.art code{font-family:ui-monospace,Menlo,Consolas,monospace;font-size:14px;color:var(--ink)}
.art .formula{font-family:ui-monospace,Menlo,Consolas,monospace;font-size:15px;background:var(--white);border:1px solid var(--line);border-left:4px solid var(--amber);padding:12px 16px;border-radius:8px;color:var(--ink);overflow-x:auto}
.art .cta{margin-top:40px;padding:22px;border:1px solid var(--line);border-radius:var(--radius);background:var(--white);box-shadow:var(--shadow-md)}
.art .cta h2{font-size:21px;margin:0}
.art .cta p{margin-top:8px;font-size:15.5px;color:var(--ink-2)}
.art .cta .row{display:flex;flex-wrap:wrap;align-items:center;gap:14px 22px;margin-top:16px}
.art .cta .more{color:var(--navy-700);font-weight:700;font-size:14.5px}
.art .src{font-size:14.5px}
.art .disc{margin-top:22px;color:var(--ink-3);font-size:14px}
.art .others{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;margin-top:14px}
.art .others a{display:block;padding:14px 16px;border:1px solid var(--line);border-radius:12px;background:var(--white);text-decoration:none;color:var(--ink);font-weight:700;font-size:15px}
.art .others a span{display:block;font-weight:500;color:var(--ink-3);font-size:13px;margin-top:3px}
.art .glist{display:grid;gap:14px;margin-top:28px}
.art .glist a{display:block;padding:20px 22px;border:1px solid var(--line);border-radius:var(--radius);background:var(--white);text-decoration:none;color:var(--ink)}
.art .glist a:hover{border-color:#C9C3B5;box-shadow:var(--shadow-md)}
.art .glist b{display:block;font-size:19px;letter-spacing:-.01em;line-height:1.25;margin-top:6px}
.art .glist span{display:block;color:var(--ink-2);font-size:15.5px;margin-top:6px}
.art .glist i{font-style:normal;font-size:12px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:var(--amber-700)}
.rv{opacity:1!important;transform:none!important}
</style>'''
ART_DISC='This guide was written with the assistance of AI tools and checked against the sources listed. Rates and rules change; confirm any figure before relying on it. Not accounting, legal or tax advice.'
def long_date(d): x=datetime.date.fromisoformat(d); return f"{x.strftime('%B')} {x.day}, {x.year}"
def head(title,desc,url,img,ld,ogtype,extra=''):
    return f'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(title)}</title>
<meta name="description" content="{html.escape(desc)}">
<link rel="canonical" href="{url}">
<meta property="og:type" content="{ogtype}"><meta property="og:site_name" content="Hive10000"><meta property="og:title" content="{html.escape(title)}"><meta property="og:description" content="{html.escape(desc)}"><meta property="og:url" content="{url}"><meta property="og:image" content="{img}">
<meta name="twitter:card" content="summary_large_image"><meta name="theme-color" content="#12263F">
{icon}
{fonts}<script type="application/ld+json">{json.dumps(ld)}</script>
{style}
{ARTICLE_CSS}{extra}
</head><body>
{sprite}{header_p}
'''
PBY={p['slug']:(p,c) for p,c in zip(PRODUCTS,cards)}
for a in ARTICLES:
    p,c=PBY[a['product']]; pname=card_parts(c)[0]
    url=f"https://hive10000.com/guides/{a['slug']}.html"; buy=f"https://hive10000.gumroad.com/l/{p['gum']}"; img=f"https://hive10000.com/assets/{p['img']}.jpg"
    org={"@type":"Organization","name":"Hive10000","url":"https://hive10000.com/"}
    ld={"@context":"https://schema.org","@type":"Article","headline":a['h1'],"description":a['desc'],"datePublished":a['date'],"dateModified":a.get('updated',a['date']),"author":org,"publisher":org,"mainEntityOfPage":url,"image":img}
    text,sources=a['body'].split('<!--SOURCES-->')
    more=guide_links([o for o in ARTICLES if o is not a])
    free_line=''.join(f'<p style="margin-top:16px;font-size:15.5px;color:var(--ink-2)">Also on this site: <a href="/{x["slug"]}.html" style="color:var(--navy-700);font-weight:700">{html.escape(x["h1"])}</a>. Direct download, no email.</p>\n' for x in FREE if x['product']==a['product'])
    open(os.path.join(DIST,'guides',a['slug']+'.html'),'w',encoding='utf-8').write(head(a['title'],a['desc'],url,img,ld,'article')+f'''<main><article class="art"><div class="wrap"><div class="col">
<div class="crumb"><a href="/">Hive10000</a> / <a href="/guides/">Guides</a></div>
<span class="kicker">{a['kicker']}</span>
<h1>{html.escape(a['h1'])}</h1>
<div class="meta">Published {long_date(a['date'])}. For small trades contractors and subcontractors.</div>
<div class="body">
{text.strip()}
</div>
<div class="cta"><h2>{pname}</h2>
<p>{a['cta']} Excel workbook, no macros, one-time purchase.</p>
<div class="row"><div class="price"><b>${p['price']}</b><span>one-time</span></div><a class="btn btn-navy" href="{buy}">Buy now <svg aria-hidden="true"><use href="#arr"/></svg></a><a class="more" href="/{p['slug']}.html">See what is in the workbook</a></div></div>
{free_line}<div class="body"><h2>Sources</h2>
{sources.strip()}
</div>
<p class="disc">{ART_DISC}</p>
{'<div class="body"><h2>More guides</h2></div><div class="others">'+more+'</div>' if more else ''}
</div></div></article></main>
{footer_p}
</body></html>''')
    urls.append(url)
if ARTICLES:
    url='https://hive10000.com/guides/'; gt='Guides for Small Trades Contractors: Estimating, Change Orders, Getting Paid | Hive10000'
    gd='Plain how-to guides for small trades contractors: labor burden, markup versus margin, change order logs. Worked examples with the numbers shown and sources listed.'
    ld={"@context":"https://schema.org","@type":"CollectionPage","name":"Hive10000 Guides","description":gd,"url":url}
    items=''.join(f'<a href="/guides/{a["slug"]}.html"><i>{a["kicker"]}</i><b>{html.escape(a["h1"])}</b><span>{a["card"]}</span></a>' for a in ARTICLES)
    items+=''.join(f'<a href="/{x["slug"]}.html"><i>{x["kicker"]}</i><b>{html.escape(x["h1"])}</b><span>{x["card"]}</span></a>' for x in FREE)
    open(os.path.join(DIST,'guides','index.html'),'w',encoding='utf-8').write(head(gt,gd,url,'https://hive10000.com/assets/hero-estimate.jpg',ld,'website')+f'''<main><section class="art"><div class="wrap"><div class="col">
<div class="crumb"><a href="/">Hive10000</a> / Guides</div>
<span class="kicker">Guides</span>
<h1>How-to guides for the office side of a trades business</h1>
<div class="meta">Worked examples with the numbers shown and the sources listed. Built for people who run crews.</div>
<div class="glist">{items}</div>
<p class="disc">{ART_DISC.replace('This guide was','These guides were')}</p>
</div></div></section></main>
{footer_p}
</body></html>''')
    urls.insert(urls.index('https://hive10000.com/contractor-book-of-prompts.html')+1,url)
# free downloads: one page per file in free/
FREE_CSS='''<style>
@media (max-width:900px){.pp-grid.fr>div:first-child{order:2}}
.pp-grid.fr .shotbig{max-width:620px}
.pp-grid.fr .kicker{margin-bottom:12px}
@media (max-width:520px){.art th,.art td{padding:9px 9px;font-size:14px}}
</style>'''
FREE_DISC='This form was built with the assistance of AI tools and reviewed for formula accuracy. Sample data is fictional. Free to use and change inside your own business; do not resell or republish the file. Not accounting, legal or tax advice.'
for x in FREE:
    p,c=PBY[x['product']]; pname=card_parts(c)[0]
    url=f"https://hive10000.com/{x['slug']}.html"; buy=f"https://hive10000.gumroad.com/l/{p['gum']}"; img=f"https://hive10000.com/assets/{x['img']}.jpg"
    org={"@type":"Organization","name":"Hive10000","url":"https://hive10000.com/"}
    ld={"@context":"https://schema.org","@type":"WebPage","name":x['h1'],"description":x['desc'],"url":url,"datePublished":x['date'],"dateModified":x.get('updated',x['date']),"primaryImageOfPage":img,"publisher":org}
    intro,rest=x['body'].split('<!--BODY-->'); text,sources=rest.split('<!--SOURCES-->')
    rel=guide_links([a for a in ARTICLES if a['product']==x['product']])
    open(os.path.join(DIST,x['slug']+'.html'),'w',encoding='utf-8').write(head(x['title'],x['desc'],url,img,ld,'website',EXTRA_CSS+FREE_CSS)+f'''<main><section class="pp"><div class="wrap">
<div class="crumb"><a href="/">Hive10000</a> / <a href="/#templates">Templates</a> / {html.escape(x['h1'])}</div>
<div class="pp-grid fr">
<div><div class="shotbig"><img src="/assets/{x['img']}.jpg" width="{x['imgw']}" height="{x['imgh']}" alt="{html.escape(x['alt'])}"></div></div>
<div>
<span class="kicker">{x['kicker']}</span>
<h1>{html.escape(x['h1'])}</h1>
<div class="file">{x['fileline']}</div>
<div class="buybox"><div class="price"><b>Free</b><span>no email</span></div><a class="btn btn-navy" href="/downloads/{x['file']}" download>Download the Excel file <svg aria-hidden="true"><use href="#arr"/></svg></a></div>
<ul class="fine"><li><svg aria-hidden="true"><use href="#chk"/></svg>Direct download, no sign-up</li><li><svg aria-hidden="true"><use href="#chk"/></svg>{x.get('fine','Prints on one US Letter page')}</li><li><svg aria-hidden="true"><use href="#chk"/></svg>Standard .xlsx, no macros</li></ul>
<div class="copy">{intro.strip()}</div>
</div></div>
</div></section>
<article class="art" style="padding-top:0"><div class="wrap"><div class="col">
<div class="body" style="margin-top:0">
{text.strip()}
</div>
<div class="cta"><h2>{pname}</h2>
<p>{x['cta']} Excel workbook, no macros, one-time purchase.</p>
<div class="row"><div class="price"><b>${p['price']}</b><span>one-time</span></div><a class="btn btn-navy" href="{buy}">Buy now <svg aria-hidden="true"><use href="#arr"/></svg></a><a class="more" href="/{p['slug']}.html">See what is in the workbook</a></div></div>
<div class="body"><h2>Sources</h2>
{sources.strip()}
</div>
<p class="disc">{FREE_DISC.replace('This form','This '+x.get('noun','form'))}</p>
{'<div class="body"><h2>Guides</h2></div><div class="others">'+rel+'</div>' if rel else ''}
</div></div></article></main>
{footer_p}
</body></html>''')
    urls.insert(urls.index('https://hive10000.com/contractor-book-of-prompts.html')+1,url)
# home page: add "Full details" links on each card and the prompt block, then inline images
home=src
if ARTICLES:
    a='<!-- FAQ -->'; assert home.count(a)==1
    items=''.join(f'<a href="/guides/{g["slug"]}.html" style="display:block;padding:20px 22px;border:1px solid var(--line);border-radius:var(--radius);background:var(--white);text-decoration:none;color:var(--ink)"><b style="display:block;font-size:18px;letter-spacing:-.01em;line-height:1.25">{html.escape(g["h1"])}</b><span style="display:block;color:var(--ink-2);font-size:15px;margin-top:6px">{g["card"]}</span></a>' for g in ARTICLES)
    items+=''.join(f'<a href="/{x["slug"]}.html" style="display:block;padding:20px 22px;border:1px solid var(--line);border-radius:var(--radius);background:var(--white);text-decoration:none;color:var(--ink)"><i style="display:block;font-style:normal;font-size:12px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:var(--amber-700);margin-bottom:6px">{x["kicker"]}</i><b style="display:block;font-size:18px;letter-spacing:-.01em;line-height:1.25">{html.escape(x["h1"])}</b><span style="display:block;color:var(--ink-2);font-size:15px;margin-top:6px">{x["card"]}</span></a>' for x in FREE)
    home=home.replace(a,f'''<!-- GUIDES (built from _source/articles by build_pages.py) -->
<section class="section" id="guides" aria-labelledby="g-h" style="background:var(--paper-2);border-top:1px solid var(--line)">
  <div class="wrap">
    <span class="kicker">Guides</span>
    <h2 class="h2" id="g-h">Work the numbers first.</h2>
    <p class="lede">Free how-to guides with worked examples and the sources listed.</p>
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:16px;margin-top:32px">{items}</div>
    <p style="margin-top:20px"><a href="/guides/" style="color:var(--navy-700);font-weight:700;font-size:15px">All guides</a></p>
  </div>
</section>

'''+a)
for p in PRODUCTS:
    a=f'<a class="btn btn-navy" href="https://hive10000.gumroad.com/l/{p["gum"]}">Buy now <svg aria-hidden="true"><use href="#arr"/></svg></a>\n          </div>'
    assert home.count(a)==1,p['slug']
    home=home.replace(a,a+f'\n          <a href="/{p["slug"]}.html" style="font-size:14px;font-weight:700;color:var(--navy-700)">Full details</a>')
a='<a class="sample" href="prompts-sample.pdf">Read a free sample (PDF)</a>'
assert home.count(a)==1; home=home.replace(a,a+'\n          <a class="sample" href="/contractor-book-of-prompts.html">Full details</a>')
open(os.path.join(DIST,'index.html'),'w',encoding='utf-8').write(inline(home))
open(os.path.join(DIST,'robots.txt'),'w').write("User-agent: *\nAllow: /\n\nSitemap: https://hive10000.com/sitemap.xml\n")
open(os.path.join(DIST,'sitemap.xml'),'w').write('<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'+''.join(f'  <url><loc>{u}</loc><lastmod>{TODAY}</lastmod></url>\n' for u in urls)+'</urlset>\n')
open(os.path.join(DIST,'CNAME'),'w').write('hive10000.com\n')
print('\n'.join(sorted(os.listdir(DIST)))); print(len(urls),'urls')
