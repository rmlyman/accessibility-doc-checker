#!/usr/bin/env python3
"""Accessibility pre-delivery checker for .docx, .pptx, and .pdf files.

Checks the minimums that Moodle 4.5-style accessibility reviews look for: document title and language,
heading structure, image alt text, table header rows, form-field tooltips, tagged PDFs, minimum font
size, and WCAG AA text contrast (4.5:1). It can also fail files that contain text matching patterns you
forbid (for example internal IDs that must never reach students) and, optionally, run a proofreading pass.

Usage:
  python a11y_check.py PATH [PATH...] [--forbid-file patterns.txt] [--exempt-regex REGEX]
                       [--proof /path/to/proofcheck.py] [--report out.json]
Exit 0 = all PASS; 1 = at least one FAIL; 2 = usage error.
"""
import sys, os, re, json, csv, zipfile, argparse
from lxml import etree

# Forbidden-text patterns are loaded from --forbid-file (one "regex | label" per line; '#' starts a comment).
FORBID = []
EXEMPT_RE = None   # files whose path matches this regex skip the forbidden-text scan (for example, answer keys)
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'

def load_forbid(path):
    out = []
    for ln in open(path, encoding='utf-8'):
        ln = ln.split('#', 1)[0].strip()
        if not ln: continue
        rx, _, label = ln.partition(' | ')
        out.append((re.compile(rx.strip(), re.I), label.strip() or rx.strip()))
    return out

def lum(hexc):
    c = [int(hexc[i:i+2], 16)/255 for i in (0, 2, 4)]
    c = [x/12.92 if x <= 0.03928 else ((x+0.055)/1.055)**2.4 for x in c]
    return 0.2126*c[0]+0.7152*c[1]+0.0722*c[2]
def contrast(a, b):
    la, lb = sorted([lum(a), lum(b)], reverse=True)
    return (la+0.05)/(lb+0.05)
def okhex(h): return bool(h) and re.fullmatch(r'[0-9A-Fa-f]{6}', h)

class R:
    def __init__(s, path, exempt): s.path, s.exempt, s.fails, s.warns = path, exempt, [], []
    def fail(s, typ, msg): s.fails.append((typ, msg))
    def warn(s, typ, msg): s.warns.append((typ, msg))

def forbid_scan(r, text, where, warn_only=False):
    if r.exempt: return
    for rx, label in FORBID:
        for m in rx.finditer(text):
            msg = f"{label}: '{text[max(0,m.start()-25):m.end()+15].strip()}' ({where})"
            (r.warn if warn_only else r.fail)('FORBIDDEN-TEXT', msg)

# ---------------- DOCX ----------------
def check_docx(r):
    import docx
    d = docx.Document(r.path)
    z = zipfile.ZipFile(r.path)
    if not (d.core_properties.title or '').strip(): r.fail('ADA-TITLE', 'core title empty')
    styles = z.read('word/styles.xml').decode('utf8', 'ignore') if 'word/styles.xml' in z.namelist() else ''
    body = z.read('word/document.xml')
    if 'w:lang' not in styles and b'w:lang' not in body: r.fail('ADA-LANG', 'no w:lang set')
    texts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells: texts.append(c.text)
    for part in z.namelist():
        if re.match(r'word/(header|footer|footnotes|endnotes)\d*\.xml', part):
            texts.append(' '.join(etree.fromstring(z.read(part)).itertext()))
    forbid_scan(r, '\n'.join(texts), 'document text')
    if not any(p.style.name.startswith('Heading') or p.style.name == 'Title' for p in d.paragraphs):
        r.fail('ADA-HEADINGS', 'no Heading styles used')
    root = etree.fromstring(body)
    for dp in root.iter(WP+'docPr'):
        if not (dp.get('descr') or '').strip() and dp.get('title') is None:
            # decorative marker (adec:decorative) counts as OK
            if not dp.xpath('.//*[local-name()="decorative" and @val="1"]'):
                r.fail('ADA-ALT', f"image '{dp.get('name')}' has no alt text")
    for i, tbl in enumerate(root.iter(W+'tbl')):
        tr = tbl.find(W+'tr')
        if tr is None or tr.find(f'{W}trPr/{W}tblHeader') is None:
            r.fail('ADA-TABLE', f'table {i+1}: first row not marked as header (tblHeader)')
    # font size: default + style + run sizes for body text
    def sz_of(run_el):
        s = run_el.find(f'{W}rPr/{W}sz')
        return int(s.get(W+'val'))/2 if s is not None else None
    small = 0
    for p in d.paragraphs + [p for t in d.tables for row in t.rows for c in row.cells for p in c.paragraphs]:
        if not p.text.strip(): continue
        st = p.style; ssz = None
        while st is not None and ssz is None:
            ssz = st.font.size.pt if st.font.size else None; st = st.base_style
        for run in p.runs:
            if not run.text.strip(): continue
            sz = run.font.size.pt if run.font.size else (ssz or 11)
            if sz < 11:
                small += 1
                if small <= 5: r.fail('ADA-FONT', f"{sz}pt text: '{run.text[:40]}'")
                elif small == 6: r.fail('ADA-FONT', 'more runs under 11 pt (first 5 shown)')
            col = run.font.color.rgb if run.font.color and run.font.color.type is not None else None
            if col is not None and okhex(str(col)):
                bg = 'FFFFFF'
                shd = p._p.find(f'{W}pPr/{W}shd')
                if shd is not None and okhex(shd.get(W+'fill')): bg = shd.get(W+'fill')
                cr = contrast(str(col), bg)
                if cr < 4.5: r.fail('ADA-CONTRAST', f"{cr:.2f}:1 #{col} on #{bg}: '{run.text[:40]}'")

# ---------------- PPTX ----------------
def check_pptx(r):
    from pptx import Presentation
    from pptx.util import Pt
    pr = Presentation(r.path)
    if not (pr.core_properties.title or '').strip(): r.fail('ADA-TITLE', 'core title empty')
    z = zipfile.ZipFile(r.path)
    if not any(b'lang="' in z.read(n) for n in z.namelist() if n.endswith('.xml') and ('slide' in n or 'presentation' in n)):
        r.fail('ADA-LANG', 'no lang attribute on text')
    for i, s in enumerate(pr.slides, 1):
        t = s.shapes.title
        if t is None or not t.text_frame.text.strip(): r.fail('ADA-SLIDETITLE', f'slide {i} has no title')
        txt = []
        for sh in s.shapes:
            el = sh._element
            for cnv in el.iter(P+'cNvPr'):
                pass
            if sh.shape_type == 13 or el.tag == P+'pic':
                c = el.find(f'.//{P}cNvPr')
                dec = el.xpath('.//*[local-name()="decorative" and @val="1"]')
                if c is not None and not (c.get('descr') or '').strip() and not dec:
                    r.fail('ADA-ALT', f"slide {i}: picture '{c.get('name')}' has no alt text")
            if sh.has_text_frame:
                for para in sh.text_frame.paragraphs:
                    for run in para.runs:
                        if not run.text.strip(): continue
                        txt.append(run.text)
                        if run.font.size is not None and run.font.size < Pt(18) and not (t is not None and sh.shape_id == t.shape_id):
                            r.fail('ADA-FONT', f"slide {i}: {run.font.size.pt}pt '{run.text[:30]}'")
                        try:
                            col = run.font.color.rgb if run.font.color.type == 1 else None
                        except Exception: col = None
                        if col is not None:
                            bg = 'FFFFFF'
                            try:
                                if sh.fill.type == 1: bg = str(sh.fill.fore_color.rgb)
                            except Exception: pass
                            cr = contrast(str(col), bg)
                            if cr < 4.5: r.fail('ADA-CONTRAST', f"slide {i}: {cr:.2f}:1 #{col} on #{bg}")
            if sh.has_table:
                for row in sh.table.rows:
                    for c in row.cells: txt.append(c.text)
        conns = sum(1 for sh in s.shapes if sh._element.tag.endswith('cxnSp'))
        if conns >= 8: r.warn('ADA-TABLE', f'slide {i}: {conns} connector lines (possible drawn grid; use a real table)')
        forbid_scan(r, '\n'.join(txt), f'slide {i}')
        if s.has_notes_slide:
            forbid_scan(r, s.notes_slide.notes_text_frame.text, f'slide {i} notes', warn_only=True)

# ---------------- PDF ----------------
def check_pdf(r):
    import pikepdf
    pdf = pikepdf.open(r.path)
    root = pdf.Root
    title = str(pdf.docinfo.get('/Title', '')).strip()
    try:
        with pdf.open_metadata() as m: title = title or (m.get('dc:title') or '')
    except Exception: pass
    if not title: r.fail('ADA-TITLE', 'no /Title')
    if '/Lang' not in root or not str(root.Lang).strip(): r.fail('ADA-LANG', 'no /Lang')
    vp = root.get('/ViewerPreferences')
    if vp is None or not bool(vp.get('/DisplayDocTitle', False)): r.fail('ADA-TITLE', 'DisplayDocTitle not true')
    mi = root.get('/MarkInfo')
    if '/StructTreeRoot' not in root or mi is None or not bool(mi.get('/Marked', False)):
        r.fail('ADA-TAGGED', 'not tagged (StructTreeRoot / MarkInfo Marked)')
    else:
        types, figs_noalt, tables = set(), 0, []
        def walk(n, depth=0):
            nonlocal figs_noalt
            if depth > 200: return
            if isinstance(n, pikepdf.Array):
                for k in n: walk(k, depth+1)
                return
            if not isinstance(n, pikepdf.Dictionary): return
            s = n.get('/S')
            if s is not None:
                s = str(s); types.add(s)
                if s == '/Figure' and not str(n.get('/Alt', '')).strip() and '/ActualText' not in n: figs_noalt += 1
                if s == '/Table': tables.append(n)
            k = n.get('/K')
            if k is not None: walk(k, depth+1)
        walk(root.StructTreeRoot.get('/K'))
        rm = root.StructTreeRoot.get('/RoleMap', {})
        mapped = {str(rm[k]) if k in rm else k for k in types}
        if not ({'/H', '/H1', '/H2', '/H3', '/H4'} & (types | mapped)): r.fail('ADA-HEADINGS', 'no heading tags')
        if figs_noalt: r.fail('ADA-ALT', f'{figs_noalt} Figure tag(s) without /Alt')
        def has_th(n, d=0):
            if d > 50: return False
            if isinstance(n, pikepdf.Array): return any(has_th(x, d+1) for x in n)
            if not isinstance(n, pikepdf.Dictionary): return False
            if str(n.get('/S', '')) == '/TH': return True
            return has_th(n.get('/K'), d+1) if '/K' in n else False
        for i, t in enumerate(tables):
            if not has_th(t): r.fail('ADA-TABLE', f'table {i+1} has no TH header cells')
    af = root.get('/AcroForm')
    if af is not None:
        for f in af.get('/Fields', []):
            if not str(f.get('/TU', '')).strip(): r.fail('ADA-FIELD', f"field '{f.get('/T')}' has no /TU tooltip")
    # text + font sizes
    try:
        from pdfminer.high_level import extract_pages
        from pdfminer.layout import LTTextContainer, LTChar
        small = total = 0; alltext = []
        for pg in extract_pages(r.path):
            for el in pg:
                if isinstance(el, LTTextContainer):
                    alltext.append(el.get_text())
                    for line in el:
                        for ch in getattr(line, '__iter__', lambda: iter(()))():
                            if isinstance(ch, LTChar) and ch.get_text().strip():
                                total += 1; small += ch.size < 10.9
        if total and small/total > 0.05: r.fail('ADA-FONT', f'{small}/{total} glyphs under 11 pt')
        forbid_scan(r, '\n'.join(alltext), 'PDF text')
    except ImportError:
        import subprocess
        t = subprocess.run(['pdftotext', r.path, '-'], capture_output=True, text=True).stdout
        forbid_scan(r, t, 'PDF text'); r.warn('ADA-FONT', 'pdfminer not installed; font size not checked')

# ---- Optional PROOF check: loads proofcheck.py (see the offline-proofcheck repo) from --proof.
# Spelling, grammar, word-choice, and Oxford-comma misses are FAILs; style hints are warnings.
PROOF_KIND = {'spelling': 'PROOF-SPELLING', 'grammar': 'PROOF-GRAMMAR', 'word-choice': 'PROOF-WORD',
              'oxford-comma': 'PROOF-OXFORD'}
def check_proof(r, proof_path):
    sys.path.insert(0, os.path.dirname(os.path.abspath(proof_path)))
    import proofcheck
    pieces, joiner = proofcheck.EXT[os.path.splitext(r.path)[1].lower()](r.path)
    issues, _ = proofcheck.check_text(pieces, joiner)
    for i in issues:
        sug = f" -> {i['suggestions'][0]}" if i['suggestions'] else ''
        msg = f"{i['location']}: '{i['text'][:60]}'{sug} [{i['rule']}]"
        if i['severity'] == 'error': r.fail(PROOF_KIND.get(i['kind'], 'PROOF-GRAMMAR'), msg)
        else: r.warn('PROOF-STYLE', msg)

def gather(paths):
    out = []
    for p in paths:
        if os.path.isdir(p):
            for dp, _, fs in os.walk(p):
                out += [os.path.join(dp, f) for f in fs if f.lower().endswith(('.pdf', '.docx', '.pptx')) and not f.startswith('~$')]
        else: out.append(p)
    return sorted(out)

def main():
    global FORBID
    ap = argparse.ArgumentParser(description='Accessibility pre-delivery checker for docx, pptx, and pdf files.')
    ap.add_argument('paths', nargs='+')
    ap.add_argument('--forbid-file', help='file of "regex | label" lines; matching text fails the file')
    ap.add_argument('--exempt-regex', help='paths matching this regex skip the forbidden-text scan (for example "answer key")')
    ap.add_argument('--proof', help='path to proofcheck.py to add a proofreading pass (optional)')
    ap.add_argument('--report', default='a11y_report.json')
    a = ap.parse_args()
    if a.forbid_file: FORBID = load_forbid(a.forbid_file)
    exempt_rx = re.compile(a.exempt_regex, re.I) if a.exempt_regex else None
    results = []
    for f in gather(a.paths):
        r = R(f, bool(exempt_rx and exempt_rx.search(f)))
        try:
            {'.pdf': check_pdf, '.docx': check_docx, '.pptx': check_pptx}[os.path.splitext(f)[1].lower()](r)
        except Exception as e: r.fail('ERROR', f'could not open/parse: {e}')
        if a.proof:
            try: check_proof(r, a.proof)
            except Exception as e: r.fail('PROOF-ERROR', f'proofcheck could not run: {e}')
        st = 'FAIL' if r.fails else 'PASS'
        print(f"{st}  {f}" + ('  [exempt from forbidden-text scan]' if r.exempt else ''))
        for t, m in r.fails: print(f"   FAIL {t}: {m}")
        for t, m in r.warns: print(f"   warn {t}: {m}")
        results.append({'file': f, 'status': st, 'exempt': r.exempt,
                        'fails': [{'type': t, 'msg': m} for t, m in r.fails],
                        'warnings': [{'type': t, 'msg': m} for t, m in r.warns]})
    json.dump(results, open(a.report, 'w'), indent=1)
    with open(os.path.splitext(a.report)[0] + '.csv', 'w', newline='') as fh:
        w = csv.writer(fh); w.writerow(['file', 'status', 'level', 'type', 'message'])
        for x in results:
            if not x['fails'] and not x['warnings']: w.writerow([x['file'], x['status'], '', '', ''])
            for i in x['fails']: w.writerow([x['file'], x['status'], 'FAIL', i['type'], i['msg']])
            for i in x['warnings']: w.writerow([x['file'], x['status'], 'warn', i['type'], i['msg']])
    nf = sum(x['status'] == 'FAIL' for x in results)
    print(f"\n{len(results)-nf}/{len(results)} PASS; report: {a.report}")
    sys.exit(1 if nf else 0)

if __name__ == '__main__': main()
