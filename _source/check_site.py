#!/usr/bin/env python3
"""Standing checks on a built Hive10000 site folder. usage: check_site.py <root>"""
import sys, os, re, json
from html.parser import HTMLParser
root=sys.argv[1]
GUM={'rlfmhv','hzhpaf','oavzfx','fhhice','vzowr','jegjor','zjwjvk'}
VOID={'meta','link','br','img','input','hr','source','area','base','col','embed','track','wbr','use','path','circle','rect','line','polyline','polygon','ellipse','stop'}
fails=[]; notes=[]
def fail(*a): fails.append(' '.join(str(x) for x in a))
pages=[]
for d,_,fs in os.walk(root):
    rel=os.path.relpath(d,root)
    if rel.split(os.sep)[0] in ('_source','.git','dist'): continue
    for f in fs:
        if f.endswith('.html'): pages.append(os.path.relpath(os.path.join(d,f),root))
pages.sort()
class P(HTMLParser):
    def __init__(s):
        super().__init__(convert_charrefs=True); s.stack=[]; s.err=[]; s.links=[]; s.imgs=[]; s.ids=set(); s.text=[]; s.skip=0; s.ld=[]; s.inld=False; s.buy=[]; s.cur_a=None; s.atext=''
    def handle_starttag(s,t,a):
        a=dict(a)
        if 'id' in a: s.ids.add(a['id'])
        if t=='a':
            s.links.append(a.get('href','')); s.cur_a=a.get('href',''); s.atext=''
        if t=='img': s.imgs.append(a.get('src',''))
        if t=='script' and a.get('type')=='application/ld+json': s.inld=True; s.ld.append('')
        if t in ('script','style'): s.skip+=1
        if t not in VOID: s.stack.append(t)
    def handle_startendtag(s,t,a):
        a=dict(a)
        if 'id' in a: s.ids.add(a['id'])
        if t=='img': s.imgs.append(a.get('src',''))
    def handle_endtag(s,t):
        if t in VOID: return
        if t in ('script','style'): s.skip-=1; s.inld=False
        if t=='a' and s.cur_a is not None:
            if 'Buy now' in s.atext or s.atext.strip().startswith('Get the'): s.buy.append((s.atext.strip(),s.cur_a))
            s.cur_a=None
        if not s.stack or s.stack[-1]!=t: s.err.append(f'close </{t}> but open {s.stack[-3:]}'); 
        if t in s.stack:
            while s.stack and s.stack.pop()!=t: pass
    def handle_data(s,d):
        if s.inld: s.ld[-1]+=d
        elif not s.skip:
            s.text.append(d)
            if s.cur_a is not None: s.atext+=d
info={}
for pg in pages:
    raw=open(os.path.join(root,pg),encoding='utf-8').read()
    vis=re.sub(r'<!--.*?-->','',raw,flags=re.S)
    p=P(); p.feed(vis); p.close()
    if p.err: fail(pg,'tag errors',p.err[:3])
    if p.stack: fail(pg,'unclosed',p.stack)
    text=' '.join(' '.join(p.text).split())
    info[pg]=dict(p=p,text=text,raw=raw)
    # gumroad
    g=[l for l in p.links if 'gumroad' in l]
    for l in g:
        m=re.fullmatch(r'https://hive10000\.gumroad\.com/l/(\w+)',l)
        if not m or m.group(1) not in GUM: fail(pg,'bad gumroad link',l)
    for t,l in p.buy:
        if not re.fullmatch(r'https://hive10000\.gumroad\.com/l/(\w+)',l): fail(pg,'buy button not gumroad',t,l)
    if not any('Buy now' in t for t,l in p.buy) and pg!='guides/index.html': fail(pg,'no Buy now button')
    info[pg]['ng']=len(g); info[pg]['nbuy']=len(p.buy)
    # dashes, wording
    if '—' in text or '–' in text or '&mdash;' in raw or '&ndash;' in raw: fail(pg,'em or en dash')
    if re.search(r'built by',text,re.I): fail(pg,'"built by" wording')
    for w in ('Steve','Burkhardt','Coach'):
        if re.search(r'\b'+w+r'\b',raw): fail(pg,'owner name',w)
    if not re.search(r'assistance of AI tools',text): fail(pg,'AI line missing')
    if not re.search(r'[Nn]ot accounting, legal or tax advice|legal, tax or accounting advice',text): fail(pg,'not-advice line missing')
    if re.search(r'Surplus',text): fail(pg,'visible Surplus text')
    if '#alerts' in ' '.join(p.links): fail(pg,'#alerts link')
    for w in ('testimonial','customers have','5 stars','reviews from'):
        if re.search(w,text,re.I): fail(pg,'social-proof wording',w)
    for b in p.ld:
        try: json.loads(b)
        except Exception as e: fail(pg,'JSON-LD invalid',e)
    if not p.ld: fail(pg,'no JSON-LD')
    if raw.count('<title>')!=1 or 'rel="canonical"' not in raw: fail(pg,'title/canonical')
# internal links
def resolve(pg,l):
    l=l.split('?')[0]
    frag=None
    if '#' in l: l,frag=l.split('#',1)
    if l=='': tgt=pg
    elif l.startswith('/'): tgt=l[1:]
    else: tgt=os.path.normpath(os.path.join(os.path.dirname(pg),l))
    if tgt=='' or tgt.endswith('/'): tgt=tgt+'index.html'
    return tgt,frag
for pg in pages:
    p=info[pg]['p']
    for l in p.links:
        if l.startswith(('http://','https://','mailto:','tel:')):
            if l.startswith('https://hive10000.com'):
                tgt,frag=resolve(pg,l[len('https://hive10000.com'):] or '/')
            else: continue
        else: tgt,frag=resolve(pg,l)
        if not os.path.isfile(os.path.join(root,tgt)): fail(pg,'missing link target',l); continue
        if frag and tgt in info and frag not in info[tgt]['p'].ids: fail(pg,'missing anchor',l)
    for s in p.imgs:
        if s.startswith('data:'): continue
        tgt,_=resolve(pg,s)
        if not os.path.isfile(os.path.join(root,tgt)): fail(pg,'missing image',s)
    for s in re.findall(r'(?:href|src|content)="(https://hive10000\.com/[^"]+\.(?:jpg|png|pdf|xlsx))"',info[pg]['raw']):
        if not os.path.isfile(os.path.join(root,s[len('https://hive10000.com/'):])): fail(pg,'missing asset url',s)
# sitemap
sm=open(os.path.join(root,'sitemap.xml')).read(); locs=re.findall(r'<loc>(.*?)</loc>',sm)
for u in locs:
    t=u[len('https://hive10000.com/'):]
    if t=='' or t.endswith('/'): t+='index.html'
    if not os.path.isfile(os.path.join(root,t)): fail('sitemap url has no file',u)
sp=set()
for u in locs:
    t=u[len('https://hive10000.com/'):]; sp.add(t+'index.html' if (t=='' or t.endswith('/')) else t)
if sp!=set(pages): fail('sitemap vs pages mismatch',sorted(sp^set(pages)))
# prices
home=info['index.html']['text']
if 'Built for people who run crews' not in home: fail('home: approved wording missing')
prices=re.findall(r'\$\d+(?:\.\d\d)?',home)
notes.append('home $ amounts: '+str({x:prices.count(x) for x in sorted(set(prices))}))
PP={'estimate-bid-sheet-template.html':19,'job-costing-tracker-template.html':19,'change-order-log-template.html':19,'invoice-payment-tracker-template.html':19,'crew-schedule-template.html':19,'contractor-book-of-prompts.html':29}
for pg in pages:
    raw=info[pg]['raw']
    pb=re.findall(r'<div class="price"><b>\$(\d+)</b>',raw)
    if pg in PP and pb!=[str(PP[pg])]: fail(pg,'price box',pb)
    notes.append(f'{pg}: gumroad links {info[pg]["ng"]}, buy/pack buttons {info[pg]["nbuy"]}, price boxes {pb}')
# pair each price box with its buy link on guides/free pages
for pg in pages:
    raw=info[pg]['raw']
    for m in re.finditer(r'<div class="price"><b>\$(\d+)</b><span>one-time</span></div><a class="btn btn-navy" href="https://hive10000\.gumroad\.com/l/(\w+)"',raw):
        want={'jegjor':59,'zjwjvk':29}.get(m.group(2),19)
        if int(m.group(1))!=want: fail(pg,'price/link mismatch',m.group(0)[:80])
print(len(pages),'pages;',len(locs),'sitemap urls')
for n in notes: print(' ',n)
print('FAILS:',len(fails))
for f in fails: print('  FAIL',f)
sys.exit(1 if fails else 0)
