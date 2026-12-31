import json, glob, os, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, PageBreak, Spacer

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
d = json.load(open(f'{ROOT}/data/raw.json', encoding='utf8'))
contacts = {}
for pat in ('out_*.json', 'out2_*.json', 'out3_[0-9]*.json', 'out4_*.json', 'out3_manual.json'):   # second pass overrides only with non-empty fields
    for f in sorted(glob.glob(f'{ROOT}/data/{pat}')):
        try:
            for c in json.load(open(f, encoding='utf8')):
                cur = contacts.setdefault(c['slug'], {'slug': c['slug']})
                for k2, v in c.items():
                    if v and k2 != 'slug':
                        cur[k2] = v
        except Exception as e:
            print('skip', f, e)

def fmt_leader(t):
    parts = [p.strip() for p in t.split(' / ') if p.strip()]
    out, i = [], 0
    while i < len(parts):
        name = parts[i]; i += 1
        cls = ''
        if i < len(parts) and re.match(r'(?i)class of', parts[i]):
            y = re.sub(r'(?i)class of\s*', '', parts[i]).strip().lstrip("'")
            cls = "'" + (y[-2:] if len(y) >= 2 else y); i += 1
        title = ''
        if i < len(parts) and not re.match(r'(?i)class of', parts[i]) and i + 1 < len(parts) and re.match(r'(?i)class of', parts[i + 1]) is None and False:
            pass
        if i < len(parts):
            # a title follows unless next token starts a new person (followed by a Class-of token)
            nxt_is_person = i + 1 < len(parts) and re.match(r'(?i)class of', parts[i + 1])
            if not nxt_is_person:
                title = parts[i]; i += 1
        out.append(name + (' (' + ', '.join(x for x in [cls, title] if x) + ')' if cls or title else ''))
    return '; '.join(out)

def fix(slug, k):
    k = dict(k)
    for f in ('address', 'phone', 'email', 'website'):
        if str(k.get(f, '')).strip().lower() in ('none', 'null', 'n/a'):
            k[f] = ''
    if slug == 'cima-energy-lp':      # staging domain of a web agency, not the company's site
        k['website'] = ''
    if slug == 'tgs-insurance-agency':  # Trustpilot-derived; official site lists this number
        k.update(email='', phone='1-866-871-6196', source='https://www.tgsinsurance.com')
    k['status'] = ('Email found' if k.get('email') else 'Phone/address only' if (k.get('phone') or k.get('address'))
                   else 'Website only - no contact published' if k.get('website') else 'Not found online')
    return k

rows = []
for r in d['all']:
    slug = r['url'].rstrip('/').split('/')[-1]
    c = d['cache'][r['url']]
    k = contacts.get(slug, {})
    lead = fmt_leader(c['lead'])
    if k.get('website') and not k['website'].startswith('http'):
        k['website'] = 'https://' + k['website']
    k = fix(slug, k)
    rows.append(dict(year=r['year'], rank=int(r['rank']) if r['rank'].isdigit() else r['rank'],
                     name=r['name'], industry=r['industry'], city=r['city'], growth=r['growth'],
                     leader=lead, email=k.get('email', ''), phone=k.get('phone', ''),
                     address=k.get('address', ''), website=k.get('website', ''),
                     source=k.get('source', ''), etype=k.get('email_type', '') or ('person' if k.get('email','') and k['email'].split('@')[0].lower() not in ('info','contact','sales','office','hello','admin','support','team','inquiries','service','estimating','marketing','help','general','mail') and '@' in k.get('email','') else ('general' if k.get('email') else '')), notes=k.get('notes', ''), status=(k.get('status') if slug in contacts else 'Not in lookup (pre-2022)'), page=r['url']))
rows.sort(key=lambda x: (-x['year'], x['rank'] if isinstance(x['rank'], int) else 999))

# contact fields apply to all years of the same company (only looked up for recent years)
cols = [('Year', 'year', 7), ('Rank', 'rank', 6), ('Company', 'name', 34), ('Email', 'email', 32), ('Email Type', 'etype', 11), ('Contact Status', 'status', 22),
        ('Phone', 'phone', 16), ('Address', 'address', 40), ('Website', 'website', 30),
        ('Aggie Leader(s)', 'leader', 40), ('Industry', 'industry', 26), ('HQ (per Aggie 100)', 'city', 22),
        ('Growth', 'growth', 10), ('Contact Source', 'source', 30), ('Lookup Notes', 'notes', 40), ('Aggie 100 Page', 'page', 30)]

wb = Workbook()
hdr_fill = PatternFill('solid', fgColor='500000')
def sheet(ws, data):
    ws.append([c[0] for c in cols])
    for x in data:
        ws.append([x[c[1]] for c in cols])
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = c[2]
        h = ws.cell(1, i); h.font = Font(bold=True, color='FFFFFF'); h.fill = hdr_fill
        h.alignment = Alignment(vertical='center', wrap_text=True)
    ws.freeze_panes = 'D2'
    ws.auto_filter.ref = ws.dimensions

ws = wb.active; ws.title = 'All Years'
sheet(ws, rows)
for y in sorted({r['year'] for r in rows}, reverse=True):
    sheet(wb.create_sheet(str(y)), [r for r in rows if r['year'] == y])
wb.save(f'{ROOT}/Aggie100_Winners_Contacts.xlsx')

# PDF: concise — rank, company, email, phone, city
ss = getSampleStyleSheet()
cell = ParagraphStyle('c', parent=ss['Normal'], fontSize=7, leading=8.5)
doc = SimpleDocTemplate(f'{ROOT}/Aggie100_Winners_Contacts.pdf', pagesize=landscape(letter),
                        leftMargin=28, rightMargin=28, topMargin=28, bottomMargin=28,
                        title='Aggie 100 Winners & Contacts')
el = [Paragraph('Aggie 100 Winners by Year - Contact Directory', ss['Title']),
      Paragraph('Source: aggie100.com (McFerrin Center, Texas A&amp;M). Contacts were looked up for 2022-2026 honorees only; '
                'some come from third-party directories (see Source column in the xlsx) and named-person or department emails are labeled in the xlsx Email Type column. '
                'Blank contact = not found after three lookup passes. Email shown where available, otherwise phone/address. '
                'Rank 71 (2007) and rank 41 (2014) are absent from the live site.', ss['Normal'])]
for y in sorted({r['year'] for r in rows}, reverse=True):
    el.append(Paragraph(f'{y} Aggie 100', ss['Heading2']))
    t = [['#', 'Company', 'Email', 'Phone', 'Address / HQ', 'Aggie leader']]
    for r in [r for r in rows if r['year'] == y]:
        addr = r['address'] or r['city']
        t.append([str(r['rank']), Paragraph(r['name'], cell), Paragraph(r['email'], cell),
                  Paragraph(r['phone'], cell), Paragraph(addr, cell), Paragraph(r['leader'], cell)])
    tb = Table(t, repeatRows=1, colWidths=[22, 150, 150, 80, 190, 140])
    tb.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#500000')),
                            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white), ('FONTSIZE', (0, 0), (-1, -1), 7),
                            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#f3eeee')]),
                            ('TOPPADDING', (0, 0), (-1, -1), 1.5), ('BOTTOMPADDING', (0, 0), (-1, -1), 1.5)]))
    el += [tb, PageBreak()]
doc.build(el)
print(len(rows), 'rows;', sum(1 for r in rows if r['email']), 'with email')
