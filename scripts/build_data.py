"""Build data.json for the Route Maps app from the uploaded timetable, planners and route maps."""
import json, re, sys, os
from collections import defaultdict
import openpyxl
from pptx import Presentation

D = sys.argv[1]  # data dir
OUT = sys.argv[2]

def F(part):
    return next(os.path.join(D, f) for f in os.listdir(D) if part in f)

def norm(s):
    s = str(s).lower().replace('&', ' and ').replace('’', "'")
    s = re.sub(r"[^a-z0-9]+", ' ', s)
    return ' '.join(s.split())

def toks(s):
    stop = {'and', 'of', 'the', 'a', 'to', 'with', 'in', 'inc', 'basic'}
    return {t.rstrip('s') for t in norm(s).split() if t not in stop}

def sim(a, b):
    A, B = toks(a), toks(b)
    if not A or not B: return 0
    return len(A & B) / len(A | B)

def clean(s):
    return ' '.join(str(s).replace('\xa0', ' ').split())

# ---------------------------------------------------------------- timetable
wb = openpyxl.load_workbook(F('Timetable'), data_only=True)
ws = wb.active
rows = [list(r) for r in ws.iter_rows(values_only=True)]
CLASS_RE = re.compile(r'^(7|8|9|10|11|12|13)[A-Za-z][A-Za-z0-9]*$')
teach = defaultdict(lambda: defaultdict(list))  # cls -> staff -> slots
TT = {}
staff = []
week = None; header = None
for r in rows:
    if r[1] in ('Week A', 'Week B'):
        week = r[1][-1]; header = r
        cols = [i for i in range(2, len(r)) if r[i] and not str(r[i]).startswith('Week')]
        TT[week] = {'h': [r[i] for i in cols], 'rows': {}, '_c': cols}
        continue
    code = r[1]
    if not code or header is None: continue
    TT[week]['rows'][code] = [clean(str(r[i]).replace('\n', ' ')) if r[i] else '' for i in TT[week]['_c']]
    if code not in staff: staff.append(code)
    for i, v in enumerate(r):
        h = header[i]
        if i < 2 or not h or not v or any(x in str(h) for x in ('Reg', 'DP', 'Break', 'Week')):
            continue
        parts = str(v).split('\n')
        cls = parts[0].strip()
        if not CLASS_RE.match(cls): continue
        room = parts[1].strip() if len(parts) > 1 else ''
        teach[cls][code].append({'w': week, 'p': h, 'r': room})

def year_of(c):
    return int(re.match(r'\d+', c).group())

# ---------------------------------------------------------------- pptx details
def pptx_details(path):
    p = Presentation(path)
    out = {}
    for s in list(p.slides)[2:]:
        title, table = None, None
        texts = []
        def walk(shapes):
            for sh in shapes:
                if sh.shape_type == 6: walk(sh.shapes); continue
                if getattr(sh, 'has_table', False) and sh.has_table:
                    nonlocal_table.append([['\n'.join(x for x in (clean(l) for l in c.text.replace('\x0b','\n').split('\n')) if x) for c in r.cells] for r in sh.table.rows])
                elif sh.has_text_frame and clean(sh.text_frame.text):
                    texts.append((sh.top or 0, clean(sh.text_frame.text.replace('\n', ' '))))
        nonlocal_table = []
        walk(s.shapes)
        texts = [t for t in texts if 'next page' not in t[1].lower() and len(t[1]) > 2]
        if not texts: continue
        title = sorted(texts)[0][1].strip(' /')
        rows = []
        for t in nonlocal_table:
            rows += [r for r in t if any(r)]
        if not rows: continue
        key = norm(title)
        if key in out: out[key]['rows'] += rows[1:]
        else: out[key] = {'title': title, 'rows': rows}
    return out

PPT = {
    'y9s1': pptx_details(F('Y9_Set_1')),
    'y9s23': pptx_details(F('set_2-3')),
    'y9s34': pptx_details(F('set_3-4')),
    'H': pptx_details(F('GCSE_Higher')),
    'F': pptx_details(F('GCSE_foundation')),
}

def match_detail(name, src):
    d = PPT[src]
    k = norm(name)
    if k in d: return d[k]
    best, bs = None, 0
    for key, v in d.items():
        s = sim(name, v['title'])
        if k and (k in key or key in k): s = max(s, 0.7)
        if s > bs: best, bs = v, s
    return best if bs >= 0.5 else None

def compact_rows(rows):
    """Turn a pptx table into display rows; drop empty columns."""
    if not rows: return None
    w = max(len(r) for r in rows)
    rows = [r + [''] * (w - len(r)) for r in rows]
    keep = [j for j in range(w) if any(r[j] for r in rows)]
    return [[r[j] for j in keep] for r in rows]

# ---------------------------------------------------------------- planners (Y9-11)
SECTION_RE = re.compile(r'^(year 1[01]|topics (higher|foundation)|set .*sow|homework)', re.I)

def list_planner(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    res = {}
    for ws in wb:
        sections = []
        cur = None
        for c in ws['A']:
            v = clean(c.value) if c.value is not None else ''
            if not v: continue
            if SECTION_RE.match(v):
                if v.lower() == 'homework': cur = None; continue
                if v.upper() == 'YEAR 10' and cur is None:
                    cur = {'name': 'Year 10', 'items': []}; sections.append(cur); continue
                if re.match(r'topics', v, re.I) and cur is not None and not cur['items']:
                    cur['name'] = 'Year 10 – ' + v.split()[-1].title(); continue
                cur = {'name': v.replace(' SoW', '').replace('YEAR', 'Year').replace('&', '/'), 'items': []}
                sections.append(cur); continue
            if cur is None:
                cur = {'name': 'Topics', 'items': []}; sections.append(cur)
            cur['items'].append(v)
        res[ws.title] = sections
    return res

classes = {}

def add_topics_from_planner(cls, sections, detail_src_for_section):
    seen = set(); out = []
    for si, sec in enumerate(sections):
        src = detail_src_for_section(sec)
        items = []
        for name in sec['items']:
            k = norm(name)
            if k in seen or k.replace(' ', '') in {norm(x).replace(' ', '') for x in []}: continue
            # collapse obvious duplicate spellings (e.g. "Two-way tables" / "2 way tables")
            k2 = k.replace('two', '2')
            if k2 in seen: continue
            seen.add(k); seen.add(k2)
            t = {'id': re.sub(r'[^a-z0-9]+', '-', k).strip('-')[:60], 'n': name}
            det = match_detail(name, src) if src else None
            if det:
                rows = compact_rows(det['rows'])
                if rows: t['d'] = rows
            items.append(t)
        out.append({'name': sec['name'], 'items': items})
    return out

y9 = list_planner(F('Y9_Route_Map_Planner'))
for cls, secs in y9.items():
    label = secs[0]['name'] if secs else ''
    src = 'y9s1' if 'Set 1' in label else 'y9s23' if '2' in label else 'y9s34'
    pretty = {'y9s1': 'Y9 Set 1', 'y9s23': 'Y9 Set 2/3', 'y9s34': 'Y9 Set 4'}[src]
    for s in secs: s['name'] = pretty + ' scheme of work'
    classes[cls] = {'scheme': pretty, 'sections': add_topics_from_planner(cls, secs, lambda s, src=src: src)}

def gcse_tier(sec):
    n = sec['name'].lower()
    if 'foundation' in n: return 'F'
    if 'higher' in n: return 'H'
    return 'F' if any(norm(x) == 'coords and linear graphs' for x in sec['items']) else 'H'

for f in ('GCSE_Y10-11', 'GCSE_Y11_Route'):
    for cls, secs in list_planner(F(f)).items():
        for s in secs:
            t = gcse_tier(s)
            yr = 'Year 11' if s['name'].lower().startswith('year 11') else 'Year 10'
            s['name'] = f"{yr} – {'Higher' if t == 'H' else 'Foundation'}"
            s['tier'] = t
        tiers = '/'.join(dict.fromkeys(('Higher' if s['tier'] == 'H' else 'Foundation') for s in secs))
        classes[cls] = {'scheme': 'GCSE ' + tiers,
                        'sections': add_topics_from_planner(cls, secs, lambda s: s['tier'])}
        if cls.startswith('11'):
            for s in classes[cls]['sections']:
                if s['name'].startswith('Year 10'): s['prev'] = True  # taught last year

# ---------------------------------------------------------------- Y7 / Y8 masters
def ks3_objectives(year):
    """block name -> list of [subtopic, description] pairs from the route-map workbook."""
    wb = openpyxl.load_workbook(F('Y7_and_Y8_Route_Maps'), data_only=True)
    blocks = {}
    for term in ('Autumn', 'Spring', 'Summer'):
        ws = wb[f'Y{year} {term}']
        cur = None
        cols = {}
        for row in ws.iter_rows(min_row=2):
            b = clean(row[1].value) if row[1].value else ''
            if b and row[0].value is not None:
                cur = blocks.setdefault(b, []); cols = {}
            if cur is None: continue
            for c in row[2:5]:
                v = clean(c.value) if c.value else ''
                if not v or v in ('Core', 'Advanced', 'Developing'): continue
                col = c.column
                words = [w for w in re.findall(r"[A-Za-z][A-Za-z']*", v) if w.lower() not in ('and', 'of', 'the', 'a', 'to', 'with', 'in', 'from', 'by', 'on', 'inc', 'or', 'for', 'using', 'all', 'given')]
                tc = sum(w[0].isupper() for w in words) / max(1, len(words))
                looks_title = len(v) < 80 and not v.endswith('.') and tc >= .6
                if looks_title:
                    cols[col] = [v, '']; cur.append(cols[col])
                elif col in cols:
                    cols[col][1] = (cols[col][1] + ' ' + v).strip()
    return blocks

def ks3(year, path, master):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[master]
    objs = ks3_objectives(year)
    terms = ['Autumn term', 'Spring term', 'Summer term']
    ti = 0
    sections = [{'name': terms[0], 'items': []}]
    block = None
    for r in ws.iter_rows(min_row=2, values_only=True):
        a, b, c, d = [(clean(x) if x is not None else '') for x in r[:4]]
        line = ' '.join([b, c]).strip()
        low = line.lower()
        if 'end of' in low and 'term' in low:
            ti += 1
            if ti < 3: sections.append({'name': terms[ti], 'items': []})
            block = None; continue
        if 'assessment' in low and not d:
            sections[-1]['items'].append({'id': re.sub(r'[^a-z0-9]+', '-', norm(line))[:40] + f'-{ti}',
                                          'n': line.title().replace(' Cut Off Point', '').replace(' Cut Off', ''),
                                          'm': 1})
            block = None; continue
        if a and re.match(r'\d', a):
            block = {'lessons': a.replace(' to ', '–') + ('' if 'lesson' in a else ' lessons'), 'b': [], 'core': [], 'adv': []}
            sections[-1]['items'].append(block)
        if block is None: continue
        if b: block['b'].append(b)
        if c: block['core'].append(c)
        if d and not re.match(r'(use paper|might not|hand out|include |inc )', d, re.I): block['adv'].append(d)
        elif d: block.setdefault('notes', []).append(d)
    # finalise blocks into tickable items
    for s in sections:
        out = []
        for it in s['items']:
            if 'm' in it: out.append(it); continue
            name = ' '.join(it['b']).replace(' & ', ' & ').strip() or it['core'][0]
            name = re.sub(r'\s+&\s*$', '', name)
            if name.upper() == 'INTRO': name = 'Intro'
            if name == 'Theme Park Tycoon' or (not it['b'] and 'Tycoon' in ' '.join(it['core'])): name = 'Enrichment'
            t = {'id': re.sub(r'[^a-z0-9]+', '-', norm(name)).strip('-')[:50], 'n': name,
                 'l': it['lessons'], 'core': it['core'], 'adv': it['adv']}
            # objectives from route map workbook
            best, bs = None, 0
            for k in objs:
                sc = sim(name, k)
                if norm(name) in norm(k) or norm(k) in norm(name): sc = max(sc, .8)
                if sc > bs: best, bs = k, sc
            if best and bs >= .4 and name not in ('Intro', 'Enrichment'):
                t['o'] = [p for p in objs[best] if p[1]]
            out.append(t)
        s['items'] = out
    return sections

y7 = ks3(7, F('Y7_Route_Map_Planner'), 'Year 7 Master')
y8 = ks3(8, F('Y8_Route_Map_Planner'), 'Year 8 Master')

for cls in teach:
    if cls.startswith('7') and cls[1:2] in 'HS' and len(cls) == 3: classes[cls] = {'scheme': 'Year 7', 'sections': y7}
    if cls.startswith('8') and cls[1:2] in 'HS' and len(cls) == 3: classes[cls] = {'scheme': 'Year 8', 'sections': y8}


# ---------------------------------------------------------------- A level (NEW + FM tabs; OLD ignored)
def fmt_num(v):
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return clean(v)

MILE_RE = re.compile(r'(assessment|ass$|mock|exam|revision)', re.I)

def alevel_sections(ws, strands, year_rows):
    """strands: list of (label, name_col, ref_fn). year_rows: list of (year label, first row, last row)."""
    secs = []
    for ylab, r0, r1 in year_rows:
        for slab, col, ref in strands:
            items = []; seen = set()
            for r in range(r0, r1 + 1):
                v = ws[f'{col}{r}'].value
                if v is None or not clean(v): continue
                name = clean(v)
                pre = re.sub(r'[^a-z0-9]', '', (ylab + slab).lower())
                tid = pre + '-' + re.sub(r'[^a-z0-9]+', '-', norm(name)).strip('-')[:50]
                while tid in seen: tid += 'x'
                seen.add(tid)
                if MILE_RE.search(name) and len(name) < 40:
                    items.append({'id': tid, 'n': name, 'm': 1}); continue
                t = {'id': tid, 'n': name}
                rr = ref(r)
                if rr: t['l'] = rr
                items.append(t)
            secs.append({'name': f'{ylab} – {slab}', 'items': items})
    return secs

wbA = openpyxl.load_workbook(F('ALevel_Route_Map'), data_only=True)
ws = wbA['NEW']
def aref(bc, cc, gc):
    def f(r):
        b, c, g = fmt_num(ws[f'{bc}{r}'].value), fmt_num(ws[f'{cc}{r}'].value), fmt_num(ws[f'{gc}{r}'].value)
        if b.lower() == 'out': return 'marked “out”'
        parts = []
        if b: parts.append(f'Book {b}')
        if c: parts.append(f'Ch {c}')
        if g: parts.append(f'CGP {g}')
        return ' · '.join(parts)
    return f
alevel = alevel_sections(ws, [('Teacher 1', 'F', aref('C', 'D', 'E')), ('Teacher 2', 'K', aref('H', 'I', 'J'))],
                         [('Year 12', 3, 48), ('Year 13', 51, 83)])
ws = wbA['FM']
def fmref(cc):
    def f(r):
        c = fmt_num(ws[f'{cc}{r}'].value)
        book = ''
        for rr in range(r, 1, -1):
            b = ws[f'B{rr}'].value
            if b: book = clean(b); break
        return ' · '.join(x for x in (book, f'Ch {c}' if c else '') if x)
    return f
further = alevel_sections(ws, [('Teacher 1', 'E', fmref('D')), ('Teacher 2', 'H', fmref('G'))],
                          [('Year 12', 3, 16), ('Year 13', 17, 29)])

def with_prev(secs, year):
    out = []
    for s in secs:
        s = dict(s)
        if year == 13 and s['name'].startswith('Year 12'): s['prev'] = True
        out.append(s)
    return out

for cls in teach:
    y = year_of(cls)
    if y in (12, 13):
        if cls.endswith('Fm'):
            classes[cls] = {'scheme': 'A level Further Maths', 'sections': with_prev(further, y)}
        elif re.fullmatch(r'1[23][A-Z]', cls):
            classes[cls] = {'scheme': 'A level Maths', 'sections': with_prev(alevel, y)}


# ---------------------------------------------------------------- Core Maths (Level 3 Mathematical Studies)
def cm_items(spec, pre):
    out = []
    for e in spec:
        if isinstance(e, str):
            out.append({'id': pre + '-' + re.sub(r'[^a-z0-9]+', '-', norm(e)).strip('-'), 'n': e, 'm': 1}); continue
        name, slides = e
        out.append({'id': pre + '-' + re.sub(r'[^a-z0-9]+', '-', norm(name)).strip('-')[:50], 'n': name,
                    'img': [f'cm/s-{n:02d}.jpg' for n in slides]})
    return out
core_y1 = [('Types of Data', [6]), ('Collecting Data', [7]), ('Numerical Calculations', [8]), ('Fermi Estimation', [11]),
    ('Representing data numerically 1', [12]), ('Percentages', [9, 10]), ('Representing data diagrammatically 1', [13]),
    ('Taxation: Income Tax and National Insurance', [53]), 'Revision', 'Assessment 1 – Paper 1 content',
    ('Review and recap 1', [22]), ('Statistical Techniques 1: The Normal Distribution', [17, 18]),
    ('Collecting and Sampling Data', [16]), ('Perimeter, Circumference and Area', [25]), ('Introduction to Spreadsheets', [4, 5]),
    ('Analyse Critically 1', [27]), ('Representing data diagrammatically 2', [31]),
    ('Statistical Techniques 2: Correlation and regression', [34, 35, 36]), 'Revision and end of year exams',
    ('Surface area and similarity', [28]), ('Project work: Analysis of Data or Personal Finance', [29])]
core_y2 = [('Representing data numerically 2', [32]), ('Interest Rates', [14]), ('Similarity and Pythagoras’ Theorem', [26]),
    ('Graphical representation', [33]), ('Review and recap 2', [30]), ('Analyse Critically 2', [41]),
    ('Repayments and credit', [43]), 'Revision and mock examinations',
    ('Statistical Techniques 3: Probabilities and estimation', [47, 48]), ('Review and recap 3', [42]),
    ('Limits of accuracy', [45]), ('Solution to financial problems', [23, 24]), ('Review and recap 4', [46]),
    'Revision and final examinations']
core = [{'name': 'Route map year 1 topics', 'items': cm_items(core_y1, 'cm1')},
        {'name': 'Route map year 2 topics (also this year)', 'items': cm_items(core_y2, 'cm2')}]
classes['12Cm'] = {'scheme': 'Core Maths (2-year route in Y12)', 'sections': core}

# ---------------------------------------------------------------- schemes (shared route maps) + class refs
schemes = {}
class_out = {}
TT_ONLY = {'10C', '11C', '11C2', '12Rm'}
for cls in sorted(teach, key=lambda c: (year_of(c), c)):
    if cls in TT_ONLY: continue
    info = classes.get(cls)
    entry = {'y': year_of(cls), 't': {k: v for k, v in teach[cls].items()}}
    if info:
        key = json.dumps(info['sections'], sort_keys=True)
        sid = next((k for k, v in schemes.items() if v['_k'] == key), None)
        if not sid:
            base = re.sub(r'[^a-z0-9]+', '', info['scheme'].lower())
            sid = base; i = 2
            while sid in schemes: sid = f'{base}{i}'; i += 1
            ov = {'Core Maths (2-year route in Y12)': ['cm'], 'Y9 Set 1': ['y9s1'], 'Y9 Set 2/3': ['y9s23'], 'Y9 Set 4': ['y9s34'], 'GCSE Higher': ['H'],
                  'GCSE Foundation': ['F'], 'GCSE Higher/Foundation': ['H', 'F']}.get(info['scheme'], [])
            schemes[sid] = {'_k': key, 'name': info['scheme'], 'sections': info['sections'], 'ov': ov}
        entry['s'] = sid
    class_out[cls] = entry
for s in schemes.values(): s.pop('_k')

overviews = {
    'y9s1': ['Year 9 Set 1 route map', ['y9s1-02.png']], 'y9s23': ['Year 9 Set 2/3 route map', ['y9s23-02.png']],
    'y9s34': ['Year 9 Set 3/4 route map', ['y9s34-02.png']],
    'H': ['GCSE Higher route map (Y10, Y11)', ['gcseh-01.png', 'gcseh-02.png']],
    'F': ['GCSE Foundation route map (Y10, Y11)', ['gcsef-01.png', 'gcsef-02.png']],
    'cm': ['Level 3 Mathematical Studies route map', ['core-02.png', 'core-03.png']],
}
for w in TT.values(): w.pop('_c')
data = {'ttonly': sorted(TT_ONLY), 'tt': TT, 'staff': sorted(staff), 'classes': class_out, 'schemes': schemes, 'overviews': overviews,
}
json.dump(data, open(OUT, 'w'), ensure_ascii=False, separators=(',', ':'))

# report
print('staff', data['staff'])
for c, e in class_out.items():
    print(c, e.get('s', '—'), {k: len(v) for k, v in e['t'].items()})
for k, s in schemes.items():
    n = sum(len(x['items']) for x in s['sections'])
    nd = sum(1 for x in s['sections'] for i in x['items'] if 'd' in i or 'o' in i)
    print('SCHEME', k, s['name'], [x['name'] for x in s['sections']], n, 'with detail', nd)
print('bytes', os.path.getsize(OUT))
