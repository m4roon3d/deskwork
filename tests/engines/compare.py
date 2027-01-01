"""Compares each sample with what an engine saved, and writes a Markdown table.
Usage: compare.py SAMPLES ENGINE=FOLDER [ENGINE=FOLDER ...]"""
import base64, io, pathlib, re, struct, sys, zipfile
import openpyxl

def parts(path):
    z = zipfile.ZipFile(path); return {n: z.read(n) for n in z.namelist()}
def text(p, pattern):
    return ''.join(v.decode('utf-8', 'ignore') for n, v in p.items() if re.fullmatch(pattern, n))
def count(pattern, s): return len(re.findall(pattern, s))

def word(path):
    p = parts(path); x = text(p, r'word/document\d*\.xml')
    return {
        'Text': 'Freight cost' in re.sub('<[^>]+>', '', x),
        'Tracked insert and delete': count(r'<w:ins ', x) > 0 and count(r'<w:del ', x) > 0,
        'Comment': count(r'<w:comment ', text(p, r'word/comments\.xml')) > 0 and 'commentReference' in x,
        'Footnote': 'footnoteReference ' in x and 'carrier invoices' in text(p, r'word/footnotes\.xml'),
        'Table of contents field': count(r'TOC ', x) > 0,
        'Headings': count(r'w:pStyle ', x) >= 3,
        'Merged cells': 'gridSpan' in x and 'vMerge' in x,
        'Landscape section': 'landscape' in x,
        'Two columns': count(r'w:num="2"', x) > 0,
        'Equation': count(r'<m:f[ >]', x) > 0 and 'a+b' in re.sub('<[^>]+>', '', x),
        'Dropdown': 'dropDownList' in x or 'comboBox' in x,
        'Header': 'Quarterly logistics' in re.sub('<[^>]+>', '', text(p, r'word/header\d*\.xml')),
        'Page number field': 'PAGE' in text(p, r'word/footer\d*\.xml'),
    }

def query(p):
    for n, d in p.items():
        if not re.fullmatch(r'customXml/item\d+\.xml', n) or not d: continue
        s = d.decode('utf-16' if d[:2] in (b'\xff\xfe', b'\xfe\xff') else 'utf-8', 'ignore')
        m = re.search(r'DataMashup[^>]*>([A-Za-z0-9+/=\s]+)<', s)
        if m:
            b = base64.b64decode(m.group(1)); size = struct.unpack('<I', b[4:8])[0]
            return zipfile.ZipFile(io.BytesIO(b[8:8 + size])).read('Formulas/Section1.m')

def excel(path, ref):
    p, r = parts(path), parts(ref)
    f, v, o = openpyxl.load_workbook(path), openpyxl.load_workbook(path, data_only=True), openpyxl.load_workbook(ref)
    sales = [x for x in o['Sales'].iter_rows(min_row=2, values_only=True)]
    want = {n: sum(x[2] * x[3] for x in sales if x[0] == n) for n in ('North', 'South', 'East', 'West')}
    got = {v['Summary'].cell(i, 1).value: v['Summary'].cell(i, 2).value for i in range(2, 6)}
    out = {
        'Formulas kept': all(str(f['Summary'].cell(i, 2).value).upper().startswith('=SUMIFS(') for i in range(2, 6)),
        'Totals correct': all(isinstance(got.get(n), (int, float)) and abs(got[n] - w) < 0.01 for n, w in want.items()),
        'Excel table': 'tblSales' in f['Sales'].tables,
        'Conditional formatting': bool(re.search(r'conditionalFormatting\b.*?cellIs.*?30', text(p, r'xl/worksheets/sheet\d+\.xml'), re.S)),
        'Chart': any(re.fullmatch(r'xl/charts/chart\d+\.xml', n) for n in p),
    }
    if query(r):
        out['Power Query steps'] = query(p) == query(r)
        out['Power Query connection'] = b'Microsoft.Mashup' in p.get('xl/connections.xml', b'')
        out['Data model'] = r['xl/model/item.data'] in p.values()
    if 'xl/vbaProject.bin' in r: out['VBA macros'] = p.get('xl/vbaProject.bin') == r['xl/vbaProject.bin']
    return out

def check(saved, ref):
    if not saved.exists() or not saved.stat().st_size: return None
    try: return word(saved) if ref.suffix == '.docx' else excel(saved, ref)
    except Exception as e: return {'Opens': False, 'error': repr(e)}

def edited(saved, ref):
    p = parts(saved); s = re.sub('<[^>]+>', '', text(p, r'word/document\d*\.xml' if ref.suffix == '.docx' else r'xl/(sharedStrings|worksheets/sheet\d+)\.xml'))
    return ('Edited by the test.' if ref.suffix == '.docx' else 'edited') in s

samples = pathlib.Path(sys.argv[1]); engines = dict(a.split('=', 1) for a in sys.argv[2:])
for ref in sorted(samples.iterdir()):
    base = check(ref, ref)   # the sample itself must pass; its totals are blank until an engine calculates them
    assert base and all(ok for k, ok in base.items() if k != 'Totals correct'), (ref.name, base)
    res = {e: check(pathlib.Path(d) / ref.name, ref) for e, d in engines.items()}
    print(f"\n### {ref.name}\n\n| Feature | {' | '.join(engines)} |\n|---|{'---|' * len(engines)}")
    for k in base:
        print(f"| {k} | " + ' | '.join('not saved' if r is None else 'kept' if r.get(k) else 'unreadable' if 'error' in r else 'LOST' for r in res.values()) + ' |')
    print('| *Test edit was saved* | ' + ' | '.join('not saved' if r is None else 'yes' if edited(pathlib.Path(d) / ref.name, ref) else 'no' for r, d in zip(res.values(), engines.values())) + ' |')
    for e, r in res.items():
        if r and 'error' in r: print(f"\n{e} could not be read: `{r['error']}`")
