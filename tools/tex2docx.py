# -*- coding: utf-8 -*-
"""Dựng bản Word (.docx) của báo cáo từ các file LaTeX trong section/
để hai bản PDF/DOCX có cùng nội dung, cùng cách đánh số mục / hình / bảng / tài liệu tham khảo.

Cách dùng:
  python tools/tex2docx.py <file_ra.docx> [--src <file_word_goc.docx>]
(chạy trong thư mục latex/, sau khi đã biên dịch main.tex để có main.aux)
"""
import copy, os, re, sys
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image

args = sys.argv[1:]
SRC = None
if '--src' in args:
    idx_src = args.index('--src')
    SRC = args[idx_src + 1]
    del args[idx_src:idx_src + 2]
OUT = args[0] if args else 'CoffeeFed_Care_Report.docx'
HERE = os.getcwd()
FONT = 'Times New Roman'
MONO = 'Consolas'
BODY_PT = 13
TEXT_W = 16.0          # cm (A4 21cm - lề trái 3 - lề phải 2)
TEXT_H = 24.0          # cm (vùng chữ ước lượng)

# ------------------------------------------------------------------ nhãn \ref & \cite
REFS = {}
if os.path.exists('main.aux'):
    for m in re.finditer(r'\\newlabel\{([^}]+)\}\{\{([^}]*)\}', open('main.aux', encoding='utf-8').read()):
        REFS[m.group(1)] = m.group(2)

BIB_NUM = {}
if os.path.exists('section/tailieuthamkhao.tex'):
    for idx_b, m in enumerate(re.finditer(r'\\bibitem\{([^}]+)\}', open('section/tailieuthamkhao.tex', encoding='utf-8').read()), 1):
        BIB_NUM[m.group(1)] = str(idx_b)

# ------------------------------------------------------------------ công thức gốc
MATH = {
    0: r'P_k', 1: r'n_k', 2: r'n_k',
    3: r'F(w)=\sum_{k=1}^{K}\frac{n_k}{n}\,F_k(w) \qquad\text{với}\qquad F_k(w)=\frac{1}{n_k}\sum_{i\in P_k} f_i(w)',
    4: r'F_k(w)', 5: r'f_i(w)', 6: r'w^{t}', 7: r'F_k', 8: r'w^{t}',
    9: r'w^{t+1}=\sum_{k=1}^{K}\frac{n_k}{n}\,w_k^{t+1}',
    10: r'F_k', 11: r'F_k(w)',
    12: r'h_k(w;\,w^{t})=F_k(w)+\frac{\mu}{2}\,\lVert w-w^{t}\rVert^{2}',
    13: r'w^{t}', 14: r'\lVert w-w^{t}\rVert^{2}', 15: r'w^{t}',
    16: r'h_k', 17: r'h_k\bigl(\varphi(x)\bigr)',
    18: r'\min_{h_k} F_k\left(h_k\circ\varphi\right)',
    19: r'\varphi_k',
    20: r'\varphi^{t+1}=\sum_{k=1}^{K}\frac{n_k}{n}\,\varphi_k^{t+1}',
    21: r'3\times10^{-4}', 22: r'1\times10^{-4}', 23: r'\mathrm{MSP}\geq\tau',
    24: r'\tau', 25: r'\tau', 26: r'\tau',
}
LATEX2IDX = {}
for k, v in MATH.items():
    LATEX2IDX.setdefault(v.strip(), k)
FALLBACK_MATH = {
    r'\mu': 'μ', r'\{h_k\}': '{hₖ}', r'\tau': 'τ', r'\alpha': 'α', r'\le': '≤', r'\ge': '≥',
    r'\rightarrow': '→', r'\leftrightarrow': '↔', r'\times': '×', r'\circ': '∘',
}

def tex_math_to_text(tex):
    if tex in FALLBACK_MATH:
        return FALLBACK_MATH[tex]
    s = tex
    s = s.replace(r'\qquad', '   ').replace(r'\quad', '  ').replace(r'\,', ' ')
    s = re.sub(r'\\(?:text|mathrm)\{([^}]*)\}', r'\1', s)
    s = re.sub(r'\\frac\{([^}]*)\}\{([^}]*)\}', r'(\1)/(\2)', s)
    s = re.sub(r'\\hat\{([A-Za-z])\}', lambda m: m.group(1) + '\u0302', s)
    for k, v in [(r'\sum', '∑'), (r'\min', 'min'), (r'\in', '∈'), (r'\circ', '∘'),
                 (r'\lVert', '‖'), (r'\rVert', '‖'), (r'\bigl(', '('), (r'\bigr)', ')'),
                 (r'\left(', '('), (r'\right)', ')'), (r'\mu', 'μ'), (r'\tau', 'τ'),
                 (r'\gamma', 'γ'), (r'\alpha', 'α'), (r'\varphi', 'φ'), (r'\le', '≤'),
                 (r'\leq', '≤'), (r'\ge', '≥'), (r'\geq', '≥'), (r'\times', '×'),
                 (r'\rightarrow', '→'), (r'\leftrightarrow', '↔'), (r'\{', '{'), (r'\}', '}')]:
        s = s.replace(k, v)
    s = re.sub(r'\s+', ' ', s).strip()
    return s

if SRC and os.path.exists(SRC):
    doc = Document(SRC)
    OMATH = [copy.deepcopy(m) for m in doc.element.body.iter(qn('m:oMath'))]
    body = doc.element.body
    for ch in list(body):
        if ch.tag != qn('w:sectPr'):
            body.remove(ch)
else:
    doc = Document()
    OMATH = []
    body = doc.element.body

sect = body.find(qn('w:sectPr'))
for tag in ('w:pgBorders', 'w:titlePg', 'w:pgNumType', 'w:cols', 'w:docGrid'):
    for e in sect.findall(qn(tag)):
        sect.remove(e)

# ------------------------------------------------------------------ styles
def set_font(style_or_run, name=FONT, size=None, bold=None, italic=None, color=None):
    f = style_or_run.font
    f.name = name
    rpr = style_or_run.element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.insert(0, rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rf.set(qn(a), name)
    for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    if size: f.size = Pt(size)
    if bold is not None: f.bold = bold
    if italic is not None: f.italic = italic
    f.color.rgb = RGBColor(0, 0, 0) if color is None else color

def get_style(name, base='Normal', kind=WD_STYLE_TYPE.PARAGRAPH):
    try:
        return doc.styles[name]
    except KeyError:
        st = doc.styles.add_style(name, kind)
        if base: st.base_style = doc.styles[base]
        return st

normal = doc.styles['Normal']
set_font(normal, size=BODY_PT)
pf = normal.paragraph_format
pf.line_spacing = 1.3
pf.space_before = Pt(0)
pf.space_after = Pt(6)
pf.first_line_indent = Cm(1)
pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

HEAD = {1: (18, 0, 18), 2: (14, 14, 8), 3: (13, 10, 6), 4: (13, 8, 4), 5: (13, 6, 3)}
for lvl, (sz, sb, sa) in HEAD.items():
    st = get_style('Heading %d' % lvl)
    set_font(st, size=sz, bold=True, italic=(lvl == 4))
    p = st.paragraph_format
    p.space_before, p.space_after = Pt(sb), Pt(sa)
    p.first_line_indent = Cm(0)
    p.left_indent = Cm(0)
    p.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.line_spacing = 1.15
    p.page_break_before = False
    # bỏ đánh số tự động có thể có trong style gốc
    ppr = st.element.get_or_add_pPr()
    for e in ppr.findall(qn('w:numPr')):
        ppr.remove(e)

# bỏ mọi nền/tô sáng kế thừa từ style của file gốc (báo cáo đen trắng)
for st in doc.styles:
    el = st.element
    for tag in ('w:shd', 'w:highlight'):
        for e in el.iter(qn(tag)):
            e.getparent().remove(e)

cap_fig = get_style('CaptionFigure')
cap_tab = get_style('CaptionTable')
for st in (cap_fig, cap_tab):
    set_font(st, size=11, bold=True)
    p = st.paragraph_format
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.first_line_indent = Cm(0)
    p.line_spacing = 1.15
p = cap_fig.paragraph_format; p.space_before, p.space_after = Pt(4), Pt(0)
p = cap_tab.paragraph_format; p.space_before, p.space_after = Pt(10), Pt(4); p.keep_with_next = True

src_st = get_style('NguonTrichDan')
set_font(src_st, size=10, italic=True)
p = src_st.paragraph_format
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p.first_line_indent = Cm(0); p.space_before = Pt(2); p.space_after = Pt(10); p.line_spacing = 1.0

cell_st = get_style('CellText')
set_font(cell_st, size=11)
p = cell_st.paragraph_format
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
p.first_line_indent = Cm(0); p.space_before = Pt(2); p.space_after = Pt(2); p.line_spacing = 1.1

list_st = get_style('ListItem')
p = list_st.paragraph_format
p.first_line_indent = Cm(0); p.space_after = Pt(3)

toc_titles = ['TOC Heading']
for k in range(1, 4):
    st = get_style('TOC %d' % k)
    set_font(st, size=13, bold=(k == 1))
    st.paragraph_format.first_line_indent = Cm(0)
    st.paragraph_format.left_indent = Cm(0.6 * (k - 1))
    st.paragraph_format.space_after = Pt(2)
    st.paragraph_format.line_spacing = 1.15
tof = get_style('Table of Figures')
set_font(tof, size=13)
tof.paragraph_format.first_line_indent = Cm(0)
tof.paragraph_format.space_after = Pt(2)
tof.paragraph_format.line_spacing = 1.15

# ------------------------------------------------------------------ tiện ích XML
def add_field(paragraph, instr, placeholder=''):
    def fc(t):
        r = OxmlElement('w:r'); f = OxmlElement('w:fldChar'); f.set(qn('w:fldCharType'), t); r.append(f); return r
    paragraph._p.append(fc('begin'))
    r = OxmlElement('w:r'); it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = ' %s ' % instr
    r.append(it); paragraph._p.append(r)
    paragraph._p.append(fc('separate'))
    run = paragraph.add_run(placeholder)
    paragraph._p.append(fc('end'))
    return run

def para_border(paragraph, side='bottom', sz=6, space=1):
    ppr = paragraph._p.get_or_add_pPr()
    bdr = ppr.find(qn('w:pBdr'))
    if bdr is None:
        bdr = OxmlElement('w:pBdr'); ppr.append(bdr)
    e = OxmlElement('w:%s' % side)
    e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), str(sz)); e.set(qn('w:space'), str(space)); e.set(qn('w:color'), '000000')
    bdr.append(e)

def add_hyperlink(paragraph, url, text, bold=False, italic=False, size=None):
    rid = paragraph.part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
    h = OxmlElement('w:hyperlink'); h.set(qn('r:id'), rid)
    r = OxmlElement('w:r'); rpr = OxmlElement('w:rPr')
    if bold: rpr.append(OxmlElement('w:b'))
    if italic: rpr.append(OxmlElement('w:i'))
    if size:
        s = OxmlElement('w:sz'); s.set(qn('w:val'), str(int(size * 2))); rpr.append(s)
    r.append(rpr)
    t = OxmlElement('w:t'); t.text = text; t.set(qn('xml:space'), 'preserve'); r.append(t)
    h.append(r); paragraph._p.append(h)

def keep_next(paragraph):
    paragraph.paragraph_format.keep_with_next = True

# ------------------------------------------------------------------ inline LaTeX
fn_counter = [0]

def find_group(s, i):
    """s[i]=='{' -> (content, index after matching '}')"""
    assert s[i] == '{', s[i:i + 30]
    depth, j = 0, i
    while j < len(s):
        c = s[j]
        if c == '\\':
            j += 2; continue
        if c == '{': depth += 1
        elif c == '}':
            depth -= 1
            if depth == 0:
                return s[i + 1:j], j + 1
        j += 1
    return s[i + 1:], len(s)

def unescape_url(u):
    return u.replace(r'\#', '#').replace(r'\%', '%').replace(r'\_', '_').replace(r'\&', '&')

def parse_inline(s, b=False, it=False, link=None):
    runs, buf = [], []
    def flush():
        if buf:
            runs.append({'k': 't', 't': ''.join(buf), 'b': b, 'i': it, 'link': link}); buf.clear()
    i = 0
    while i < len(s):
        c = s[i]
        if c == '\\':
            m = re.match(r'\\([A-Za-z@]+\*?)', s[i:])
            if not m:
                ch = s[i + 1] if i + 1 < len(s) else ''
                if ch in '_%&#${}': buf.append(ch)
                elif ch == ',': buf.append('\u2009')
                elif ch == ' ': buf.append(' ')
                elif ch == '-': pass
                elif ch == '\\': flush(); runs.append({'k': 'br'})
                i += 2; continue
            name = m.group(1); j = i + len(m.group(0))
            if name in ('textbf', 'textit', 'emph'):
                g, j = find_group(s, j); flush()
                runs += parse_inline(g, b or name == 'textbf', it or name != 'textbf', link)
            elif name == 'href':
                u, j = find_group(s, j); t, j = find_group(s, j); flush()
                runs += parse_inline(t, b, it, unescape_url(u))
            elif name == 'url':
                u, j = find_group(s, j); flush()
                runs.append({'k': 't', 't': unescape_url(u), 'b': b, 'i': it, 'link': unescape_url(u)})
            elif name == 'footnote':
                g, j = find_group(s, j); flush()
                runs.append({'k': 'fn', 'id': fn_counter[0]}); fn_counter[0] += 1
            elif name == 'newline':
                flush(); runs.append({'k': 'br'})
            elif name == 'cite':
                g, j = find_group(s, j)
                nums = [BIB_NUM.get(k.strip(), k.strip()) for k in g.split(',')]
                buf.append(''.join('[%s]' % n for n in nums))
            elif name == 'texttt':
                g, j = find_group(s, j); flush()
                runs += parse_inline(g, b, it, link)
            elif name in ('ref',):
                g, j = find_group(s, j); buf.append(REFS.get(g, '??'))
            elif name in ('label', 'cellcolor', 'Needspace*', 'Needspace', 'needspace', 'phantomsection'):
                if j < len(s) and s[j] == '{': _, j = find_group(s, j)
            elif name == 'addcontentsline':
                for _ in range(3):
                    if j < len(s) and s[j] == '{': _, j = find_group(s, j)
            elif name in ('textbackslash',):
                buf.append('\\'); j = j + 2 if s[j:j + 2] == '{}' else j
            elif name == 'textasciitilde':
                buf.append('~'); j = j + 2 if s[j:j + 2] == '{}' else j
            elif name in ('allowbreak', 'hd', 'centering', 'raggedright', 'arraybackslash', 'bfseries', 'noindent', 'par', 'hfill', 'FloatBarrier', 'cleardoublepage', 'clearpage'):
                if s[j:j + 2] == '{}': j += 2
            elif name == 'placeholder':
                g, j = find_group(s, j); flush()
                runs += parse_inline('(' + g + ')', b, True, link)
            else:
                if j < len(s) and s[j] == '{':
                    g, j = find_group(s, j); flush(); runs += parse_inline(g, b, it, link)
            i = j; continue
        if c == '$':
            j = s.index('$', i + 1)
            flush(); runs.append({'k': 'math', 'tex': s[i + 1:j].strip()})
            i = j + 1; continue
        if c == '{' or c == '}':
            i += 1; continue
        if c == '~':
            buf.append('\u00a0'); i += 1; continue
        if s.startswith('--', i):
            buf.append('–'); i += 2; continue
        if s.startswith('^{}', i):
            buf.append('^'); i += 3; continue
        buf.append(c); i += 1
    flush()
    return runs

def emit_runs(p, runs, size=None, base_bold=False, base_italic=False):
    for r in runs:
        k = r['k']
        if k == 't':
            txt = r['t']
            if not txt: continue
            if r.get('link'):
                add_hyperlink(p, r['link'], txt, r['b'] or base_bold, r['i'] or base_italic, size)
            else:
                run = p.add_run(txt)
                if r['b'] or base_bold: run.bold = True
                if r['i'] or base_italic: run.italic = True
                if size: run.font.size = Pt(size)
        elif k == 'br':
            p.add_run().add_break()
        elif k == 'fn':
            run = p.add_run()
            rpr = run._r.get_or_add_rPr()
            va = OxmlElement('w:vertAlign'); va.set(qn('w:val'), 'superscript'); rpr.append(va)
            fr = OxmlElement('w:footnoteReference'); fr.set(qn('w:id'), str(r['id']))
            run._r.append(fr)
        elif k == 'math':
            idx = LATEX2IDX.get(r['tex'])
            if idx is not None and idx < len(OMATH):
                p._p.append(copy.deepcopy(OMATH[idx]))
            else:
                run = p.add_run(tex_math_to_text(r['tex']))
                run.italic = True
                if size: run.font.size = Pt(size)

def add_par(text, style=None, align=None, indent=True, size=None, bold=False, italic=False):
    p = doc.add_paragraph(style=style)
    if align is not None: p.alignment = align
    if not indent: p.paragraph_format.first_line_indent = Cm(0)
    emit_runs(p, parse_inline(text), size, bold, italic)
    return p

# ------------------------------------------------------------------ đánh số
cnt = {'ch': 0, 'sec': 0, 'sub': 0, 'subsub': 0, 'fig': 0, 'tab': 0, 'eq': 0}

def heading(level, title, numbered=True, new_page=False):
    if level == 1:
        p = doc.add_paragraph(style='Heading 1')
        p.paragraph_format.page_break_before = new_page
        if numbered:
            cnt.update(ch=cnt['ch'] + 1, sec=0, sub=0, subsub=0, fig=0, tab=0, eq=0)
            title = '%d. %s' % (cnt['ch'], title)
    else:
        p = doc.add_paragraph(style='Heading %d' % level)
        if level == 2:
            cnt.update(sec=cnt['sec'] + 1, sub=0, subsub=0)
            title = '%d.%d  %s' % (cnt['ch'], cnt['sec'], title)
        elif level == 3:
            cnt.update(sub=cnt['sub'] + 1, subsub=0)
            title = '%d.%d.%d  %s' % (cnt['ch'], cnt['sec'], cnt['sub'], title)
        elif level == 4:
            cnt['subsub'] += 1
            title = '%d.%d.%d.%d  %s' % (cnt['ch'], cnt['sec'], cnt['sub'], cnt['subsub'], title)
    emit_runs(p, parse_inline(title))
    return p

# ------------------------------------------------------------------ hình
def img_size_cm(path, wfrac, maxh):
    w, h = Image.open(path).size
    width = TEXT_W * wfrac
    height = width * h / w
    if height > maxh:
        width = maxh * w / h
    return width

def figure(block):
    imgs = re.findall(r'\\includegraphics\[([^\]]*)\]\{([^}]*)\}', block)
    cap = re.search(r'\\caption\{', block)
    cap_txt, _ = find_group(block, cap.end() - 1) if cap else ('', 0)
    src = re.search(r'\\nguonhinh\{', block)
    src_txt, _ = find_group(block, src.end() - 1) if src else (None, 0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    keep_next(p)
    if imgs:
        for k, (opt, path) in enumerate(imgs):
            mw = re.search(r'width=([\d.]*)\\linewidth', opt)
            wf = float(mw.group(1)) if mw and mw.group(1) else 1.0
            mh = re.search(r'height=([\d.]+)\\textheight', opt)
            hf = float(mh.group(1)) if mh else 0.72
            full = os.path.join(HERE, path if path.startswith('images') else os.path.join('images', path))
            wcm = img_size_cm(full, wf, TEXT_H * hf)
            if k: p.add_run('  ')
            p.add_run().add_picture(full, width=Cm(wcm))
    else:
        ph = re.search(r'\\textit\{([^}]*)\}', block)
        r = p.add_run(ph.group(1) if ph else '(Chưa có hình ảnh minh họa)')
        r.italic = True
    if cap_txt:
        cnt['fig'] += 1
        c = doc.add_paragraph(style='CaptionFigure')
        if src_txt: keep_next(c)
        emit_runs(c, parse_inline('Hình %d.%d: %s' % (cnt['ch'], cnt['fig'], cap_txt)))
    if src_txt:
        s = doc.add_paragraph(style='NguonTrichDan')
        emit_runs(s, parse_inline('Nguồn: ' + src_txt))

# ------------------------------------------------------------------ bảng
def split_cells(row):
    cells, depth, cur, i = [], 0, '', 0
    while i < len(row):
        c = row[i]
        if c == '\\' and i + 1 < len(row):
            cur += row[i:i + 2]; i += 2; continue
        if c == '{': depth += 1
        elif c == '}': depth -= 1
        if c == '&' and depth == 0:
            cells.append(cur); cur = ''
        else:
            cur += c
        i += 1
    cells.append(cur)
    return [x.strip() for x in cells]

def col_widths(spec):
    toks = [t for t in re.split(r'(?=>\{)', spec.strip('|')) if t.strip('|')]
    fixed, xs = [], []
    for t in toks:
        m = re.search(r'p\{([\d.]+)cm\}', t)
        if m: fixed.append(max(1.5, float(m.group(1)))); xs.append(None)   # đủ chỗ cho "Trung bình"
        else:
            h = re.search(r'hsize=([\d.]+)\\hsize', t)
            fixed.append(None); xs.append(float(h.group(1)) if h else 1.0)
    avail = TEXT_W - sum(f for f in fixed if f) - 0.2 * len(toks)
    tot = sum(x for x in xs if x) or 1
    return [f if f else max(1.2, avail * x / tot) for f, x in zip(fixed, xs)]

def set_cell_width(cell, cm):
    tcpr = cell._tc.get_or_add_tcPr()
    w = tcpr.find(qn('w:tcW'))
    if w is None: w = OxmlElement('w:tcW'); tcpr.append(w)
    w.set(qn('w:w'), str(int(cm * 567))); w.set(qn('w:type'), 'dxa')

def table_borders(tbl):
    tblPr = tbl._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:%s' % side)
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '4'); e.set(qn('w:space'), '0'); e.set(qn('w:color'), '000000')
        b.append(e)
    tblPr.append(b)
    mar = OxmlElement('w:tblCellMar')
    for side, v in (('top', 50), ('bottom', 50), ('left', 85), ('right', 85)):
        e = OxmlElement('w:%s' % side); e.set(qn('w:w'), str(v)); e.set(qn('w:type'), 'dxa'); mar.append(e)
    tblPr.append(mar)

def fix_layout(t, widths):
    """Cố định độ rộng cột để Word không tự co cột."""
    t.autofit = False
    tblPr = t._tbl.tblPr
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
    tw = tblPr.find(qn('w:tblW'))
    if tw is None: tw = OxmlElement('w:tblW'); tblPr.append(tw)
    tw.set(qn('w:w'), str(int(sum(widths) * 567))); tw.set(qn('w:type'), 'dxa')
    grid = t._tbl.tblGrid
    for gc, w in zip(grid.findall(qn('w:gridCol')), widths):
        gc.set(qn('w:w'), str(int(w * 567)))

def fill_cell(cell, text, size, bold=False, center=False):
    cell.paragraphs[0]._p.getparent().remove(cell.paragraphs[0]._p)
    parts = re.split(r'\s*\\newline\s*', text)
    for part in parts:
        p = cell.add_paragraph(style='CellText')
        if center: p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        emit_runs(p, parse_inline(part), size, bold)

def table(block, size_name):
    size = {'normalsize': 12, 'small': 11, 'footnotesize': 10, 'scriptsize': 9}.get(size_name, 11)
    spec_m = re.search(r'\\begin\{xltabular\}\{\\linewidth\}\{(.*)\}\s*$', block, re.M)
    widths = col_widths(spec_m.group(1))
    centered = ['centering' in t for t in re.split(r'(?=>\{)', spec_m.group(1).strip('|')) if t.strip('|')]
    cap = re.search(r'\\caption\{', block); cap_txt, _ = find_group(block, cap.end() - 1)
    src = re.search(r'\\nguonbang\{', block); src_txt, _ = find_group(block, src.end() - 1) if src else (None, 0)
    lines = block.split('\n')
    head_line = next(l for l in lines if l.startswith(r'\rowcolor{headbg}'))
    end_head_idx = next(idx for idx, l in enumerate(lines) if l.strip() in (r'\endhead', r'\endlastfoot'))
    end_tab_idx = next(idx for idx, l in enumerate(lines) if l.strip().startswith(r'\end{xltabular}'))
    body_lines = lines[end_head_idx + 1: end_tab_idx]
    rows = [head_line.replace(r'\rowcolor{headbg}', '')] + [l for l in body_lines if l.strip()]
    ncol = len(widths)
    cnt['tab'] += 1
    c = doc.add_paragraph(style='CaptionTable')
    emit_runs(c, parse_inline('Bảng %d.%d: %s' % (cnt['ch'], cnt['tab'], cap_txt)))
    t = doc.add_table(rows=0, cols=ncol)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_borders(t)
    fix_layout(t, widths)
    for ri, row in enumerate(rows):
        row = re.sub(r'\\\\\s*\\hline\s*$', '', row.strip())
        cells = t.add_row().cells
        tr = t.rows[-1]._tr
        trpr = tr.get_or_add_trPr()
        cs = OxmlElement('w:cantSplit'); trpr.append(cs)
        if ri == 0:
            th = OxmlElement('w:tblHeader'); trpr.append(th)
        for k, cell in enumerate(cells): set_cell_width(cell, widths[k])
        if row.startswith(r'\multicolumn{'):
            _, j = find_group(row, len(r'\multicolumn'))      # số cột
            _, j = find_group(row, j)                          # định dạng cột
            g, _ = find_group(row, j)                          # nội dung
            merged = cells[0].merge(cells[-1])
            fill_cell(merged, g, size, bold=True)
            continue
        vals = split_cells(row)
        for k in range(ncol):
            fill_cell(cells[k], vals[k] if k < len(vals) else '', size,
                      bold=(ri == 0), center=(ri == 0 or centered[k]))
    if src_txt:
        s = doc.add_paragraph(style='NguonTrichDan')
        emit_runs(s, parse_inline('Nguồn: ' + src_txt))
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)

# ------------------------------------------------------------------ danh sách
def list_item(text, depth, label):
    p = doc.add_paragraph(style='ListItem')
    pf = p.paragraph_format
    pf.left_indent = Cm(0.9 + 0.8 * depth)
    pf.first_line_indent = Cm(-0.6)
    pf.tab_stops.add_tab_stop(Cm(0.9 + 0.8 * depth))
    p.add_run(label + '\t')
    emit_runs(p, parse_inline(text))

def alpha(n): return 'abcdefghijklmnopqrstuvwxyz'[n - 1]

# ------------------------------------------------------------------ khối nội dung (noidung.tex)
def convert_body(text):
    lines = text.split('\n')
    i, stack, para = 0, [], []
    def flush_para():
        if para:
            s = ' '.join(x.strip() for x in para).strip()
            para.clear()
            if s:
                if s.startswith(r'\placeholder'):
                    add_par(s, italic=True)
                else:
                    add_par(s)
    while i < len(lines):
        ln = lines[i].rstrip()
        st = ln.strip()
        if not st or st.startswith('%') or st.startswith(r'\Needspace') or st.startswith(r'\needspace') or st in (r'\FloatBarrier', r'\cleardoublepage', r'\clearpage'):
            flush_para(); i += 1; continue
        m = re.match(r'\\(chapter|section|subsection|subsubsection|paragraph)(\*?)\{', st)
        if m:
            flush_para()
            title, _ = find_group(st, m.end() - 1)
            starred = (m.group(2) == '*')
            lvl = {'chapter': 1, 'section': 2, 'subsection': 3, 'subsubsection': 4, 'paragraph': 5}[m.group(1)]
            if lvl == 5:
                p = doc.add_paragraph(style='Heading 5'); emit_runs(p, parse_inline(title))
            else:
                heading(lvl, title, numbered=(not starred), new_page=(lvl == 1))
            i += 1; continue
        if st.startswith(r'\phantomsection') and 'Tài liệu tham khảo' in st:
            flush_para(); heading(1, 'Tài liệu tham khảo', numbered=False, new_page=True); i += 1; continue
        if st.startswith(r'\begin{thebibliography}') or st.startswith(r'\end{thebibliography}'):
            i += 1; continue
        if st.startswith(r'\bibitem'):
            flush_para()
            mm = re.match(r'\\bibitem\{([^}]+)\}\s*(.*)', st)
            ref_num = BIB_NUM.get(mm.group(1), mm.group(1))
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(1.0)
            p.paragraph_format.first_line_indent = Cm(-1.0)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(1.0))
            p.add_run('[%s]\t' % ref_num)
            emit_runs(p, parse_inline(mm.group(2)))
            i += 1; continue
        if st.startswith(r'\begin{center}') and r'\includegraphics' in st:
            flush_para()
            figure(st)
            i += 1; continue
        if st.startswith(r'\begin{figure}'):
            flush_para()
            j = i
            while not lines[j].strip().startswith(r'\end{figure}'): j += 1
            figure('\n'.join(lines[i:j + 1])); i = j + 1; continue
        mt = re.match(r'\\begingroup\\(normalsize|small|footnotesize|scriptsize)', st)
        if mt:
            flush_para()
            j = i
            while not lines[j].strip().startswith(r'\endgroup'): j += 1
            if j + 1 < len(lines) and lines[j + 1].strip().startswith(r'\nguonbang'):
                j += 1
            table('\n'.join(lines[i:j + 1]), mt.group(1)); i = j + 1; continue
        if st == r'\begin{equation}':
            flush_para()
            tex = lines[i + 1].strip()
            cnt['eq'] += 1
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(TEXT_W / 2), WD_TAB_ALIGNMENT.CENTER)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(TEXT_W), WD_TAB_ALIGNMENT.RIGHT)
            p.add_run('\t')
            emit_runs(p, [{'k': 'math', 'tex': tex}])
            p.add_run('\t(%d.%d)' % (cnt['ch'], cnt['eq']))
            i += 3; continue
        mb = re.match(r'\\begin\{(itemize|enumerate)\}(\[label=\\(alph|arabic)\*.?\])?', st)
        if mb:
            flush_para()
            stack.append([mb.group(1), mb.group(3) or 'arabic', 0]); i += 1; continue
        if st.startswith(r'\end{itemize}') or st.startswith(r'\end{enumerate}'):
            flush_para(); stack.pop(); i += 1; continue
        if st.startswith(r'\item'):
            flush_para()
            env = stack[-1]; env[2] += 1
            if env[0] == 'itemize':
                label = '•' if len(stack) == 1 else '–'
            else:
                label = (alpha(env[2]) + ')') if env[1] == 'alph' else ('%d.' % env[2])
            list_item(st[5:].strip(), len(stack) - 1, label)
            i += 1; continue
        para.append(ln); i += 1
    flush_para()

# ------------------------------------------------------------------ phần mở đầu (section/modau.tex)
MODAU = open('section/modau.tex', encoding='utf-8').read()

def front_section(title, start_marker, end_marker=None):
    heading(1, title, numbered=False, new_page=True)
    start_idx = MODAU.index(start_marker) + len(start_marker)
    seg = MODAU[start_idx: MODAU.index(end_marker)] if end_marker else MODAU[start_idx:]
    for blk in re.split(r'\n\s*\n', seg):
        b = blk.strip()
        if not b or b.startswith('\\vspace') and '\n' not in b: continue
        if 'minipage' in b:
            p = add_par('Nhóm thực hiện', align=WD_ALIGN_PARAGRAPH.RIGHT, indent=False, bold=True)
            p.paragraph_format.space_before = Pt(24); p.paragraph_format.right_indent = Cm(1.5)
            continue
        if 'ABSTRACT' in b:
            p = add_par('ABSTRACT', align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, bold=True, size=14)
            p.paragraph_format.space_before = Pt(24)
            rest = b.split('\\par}', 1)[1] if '\\par}' in b else ''
            rest = re.sub(r'\\vspace\{[^}]*\}', '', rest).strip()
            if rest: add_par(rest)
            continue
        b = re.sub(r'\\(medskip|noindent|bigskip)\s*', '', b)
        b = re.sub(r'\\vspace\*?\{[^}]*\}', '', b).strip()
        if b:
            add_par(b, indent=not b.startswith(r'\textbf{'))

def toc_block(title, instr):
    heading(1, title, numbered=False, new_page=True)
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    add_field(p, instr, 'Nhấn chuột phải vào đây và chọn "Update Field" để cập nhật.')

# ------------------------------------------------------------------ header/footer
LOGO = os.path.join(HERE, 'images', 'logo_hcmut.png')

def clear_hf(part):
    for p in list(part.paragraphs)[1:]:
        p._p.getparent().remove(p._p)
    for t in list(part.tables):
        t._tbl.getparent().remove(t._tbl)
    p = part.paragraphs[0]
    for r in list(p._p):
        if r.tag != qn('w:pPr'): p._p.remove(r)
    return p

def setup_header_footer(section, fmt):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    hp = clear_hf(section.header)
    hp.paragraph_format.first_line_indent = Cm(0)
    hp.paragraph_format.line_spacing = 1.0
    hp.paragraph_format.space_after = Pt(2)
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(1.4))
    r = hp.add_run(); r.add_picture(LOGO, height=Cm(0.95))
    t = hp.add_run('\tTrường Đại học Bách khoa, Tp. Hồ Chí Minh'); set_font(t, MONO, 10)
    t.add_break()
    t2 = hp.add_run('\tKhoa Khoa học và Kỹ thuật máy tính'); set_font(t2, MONO, 10)
    para_border(hp, 'bottom', 6, 4)
    fp = clear_hf(section.footer)
    fp.paragraph_format.first_line_indent = Cm(0)
    fp.paragraph_format.line_spacing = 1.0
    fp.paragraph_format.tab_stops.add_tab_stop(Cm(TEXT_W), WD_TAB_ALIGNMENT.RIGHT)
    para_border(fp, 'top', 6, 4)
    a = fp.add_run('Đồ án chuyên ngành - CoffeeFed Care - Học kỳ 261\tTrang '); set_font(a, MONO, 9)
    set_font(add_field(fp, 'PAGE', '1'), MONO, 9)
    b = fp.add_run('/'); set_font(b, MONO, 9)
    set_font(add_field(fp, 'SECTIONPAGES', '1'), MONO, 9)
    sp = section._sectPr
    for e in sp.findall(qn('w:pgNumType')): sp.remove(e)
    pg = OxmlElement('w:pgNumType'); pg.set(qn('w:fmt'), fmt); pg.set(qn('w:start'), '1')
    sp.append(pg)

def page_setup(section):
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin, section.right_margin = Cm(3), Cm(2)
    section.top_margin, section.bottom_margin = Cm(3.2), Cm(2.6)
    section.header_distance, section.footer_distance = Cm(1.2), Cm(1.2)

# ================================================================== DỰNG TÀI LIỆU
# ---- Trang bìa
sec0 = doc.sections[0]
page_setup(sec0)
sec0.top_margin, sec0.bottom_margin = Cm(2.6), Cm(2.4)
sec0.left_margin, sec0.right_margin = Cm(2.6), Cm(2.6)

def cover_line(text, size, bold=True, before=0, after=0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(before), Pt(after)
    p.paragraph_format.line_spacing = 1.1
    r = p.add_run(text); r.bold = bold; r.font.size = Pt(size)
    return p

cover_line('ĐẠI HỌC QUỐC GIA THÀNH PHỐ HỒ CHÍ MINH', 14, before=24)
cover_line('TRƯỜNG ĐẠI HỌC BÁCH KHOA', 14)
cover_line('KHOA KHOA HỌC VÀ KỸ THUẬT MÁY TÍNH', 14)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Cm(0); p.paragraph_format.space_before = Pt(24)
p.paragraph_format.line_spacing = 1.0
p.add_run().add_picture(LOGO, width=Cm(3.4))
cover_line('BÁO CÁO', 20, before=40)
cover_line('ĐỒ ÁN CHUYÊN NGÀNH', 20)
cover_line('COFFEEFED CARE - NỀN TẢNG ỨNG DỤNG AI SÀNG LỌC', 15, before=22)
cover_line('SỨC KHỎE CÂY CÀ PHÊ LIÊN NÔNG TRẠI.', 15)
p = cover_line('HỌC KỲ 261 NĂM HỌC 2026-2027', 13, before=8, after=6)
para_border(p, 'bottom', 6, 8)

def info_table(rows, widths, after_border=False, bold_first=True, size=12):
    t = doc.add_table(rows=0, cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row in rows:
        cells = t.add_row().cells
        for k, v in enumerate(row):
            set_cell_width(cells[k], widths[k])
            p = cells[k].paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_after = Pt(1); p.paragraph_format.line_spacing = 1.1
            r = p.add_run(v); r.font.size = Pt(size)
            if k == 0 and bold_first: r.bold = True
    return t

info_table([('Ngành:', 'KHOA HỌC MÁY TÍNH'), ('GVHD:', 'PGS. TS. VÕ THỊ NGỌC CHÂU')], [2.2, 8.5])
p = doc.add_paragraph(); p.paragraph_format.first_line_indent = Cm(0)
p.paragraph_format.space_after = Pt(10); p.paragraph_format.line_spacing = 1.0
para_border(p, 'bottom', 6, 1)
info_table([('SVTH 1:', 'HUỲNH NHẬT LINH', '–', '2311847'),
            ('SVTH 2:', 'CAO THÀNH LỘC', '–', '2311942'),
            ('SVTH 3:', 'ĐỖ QUANG LONG', '–', '2311896')], [1.9, 5.2, 1.0, 2.4], bold_first=False)
cover_line('TP. HỒ CHÍ MINH, THÁNG 12/2026', 12, bold=False, before=70)

# khung viền trang bìa
pgb = OxmlElement('w:pgBorders'); pgb.set(qn('w:offsetFrom'), 'page')
for side in ('top', 'left', 'bottom', 'right'):
    e = OxmlElement('w:%s' % side)
    e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '18'); e.set(qn('w:space'), '28'); e.set(qn('w:color'), '1A1AAE')
    pgb.append(e)

# ---- Phần mở đầu
doc.add_section(WD_SECTION.NEW_PAGE)
cover_sect = doc.sections[0]
cover_sect._sectPr.append(pgb)
cover_sect.header.is_linked_to_previous = False
cover_sect.footer.is_linked_to_previous = False
clear_hf(cover_sect.header); clear_hf(cover_sect.footer)

front = doc.sections[1]
page_setup(front)
setup_header_footer(front, 'lowerRoman')

front_section('Lời cam đoan', r'\frontchapter{Lời cam đoan}', r'\frontchapter{Lời cảm ơn}')
front_section('Lời cảm ơn', r'\frontchapter{Lời cảm ơn}', r'\frontchapter{Tóm tắt}')
front_section('Tóm tắt', r'\frontchapter{Tóm tắt}', None)
toc_block('Mục lục', r'TOC \o "1-3" \h \z \u')

# danh mục viết tắt
VT = open('section/viettat.tex', encoding='utf-8').read()
heading(1, 'Danh mục từ viết tắt', numbered=False, new_page=True)
t = doc.add_table(rows=0, cols=3); t.alignment = WD_TABLE_ALIGNMENT.CENTER; table_borders(t)
fix_layout(t, [3.0, 6.3, 6.3])
vt_rows = [l for l in VT.split('\n') if l.strip().endswith(r'\\ \hline') and '&' in l]
seen = set()
for ri, row in enumerate(vt_rows):
    row = re.sub(r'\\\\\s*\\hline\s*$', '', row.strip())
    if row in seen: continue
    seen.add(row)
    vals = split_cells(row)
    cells = t.add_row().cells
    if ri == 0:
        trpr = t.rows[-1]._tr.get_or_add_trPr(); trpr.append(OxmlElement('w:tblHeader'))
    for k, w in enumerate((3.0, 6.3, 6.3)):
        set_cell_width(cells[k], w)
        fill_cell(cells[k], vals[k], 11, bold=(ri == 0 or k == 0), center=(ri == 0))

toc_block('Danh mục hình ảnh', r'TOC \h \z \t "CaptionFigure,1"')
toc_block('Danh mục bảng biểu', r'TOC \h \z \t "CaptionTable,1"')

# ---- Nội dung chính
doc.add_section(WD_SECTION.NEW_PAGE)
main_sect = doc.sections[2]
page_setup(main_sect)
setup_header_footer(main_sect, 'decimal')
BODY_FILES = [
    'section/chuong1.tex', 'section/chuong2.tex', 'section/chuong3.tex',
    'section/chuong4.tex', 'section/chuong5.tex', 'section/chuong6.tex',
    'section/chuong7.tex', 'section/chuong8.tex',
    'section/tailieuthamkhao.tex', 'section/phuluc.tex',
]
convert_body('\n\n'.join(open(f, encoding='utf-8').read() for f in BODY_FILES))

# chương đầu của phần chính không cần ngắt trang (đã ngắt section)
for p in doc.paragraphs:
    if p.style.name == 'Heading 1' and p.text.startswith('1. '):
        p.paragraph_format.page_break_before = False
        break

# yêu cầu Word cập nhật mục lục / số trang khi mở file
settings = doc.settings.element
uf = OxmlElement('w:updateFields'); uf.set(qn('w:val'), 'true')
settings.append(uf)

doc.core_properties.title = 'CoffeeFed Care – Báo cáo Đồ án chuyên ngành'
doc.core_properties.author = 'Huỳnh Nhật Linh, Cao Thành Lộc, Đỗ Quang Long'
doc.save(OUT)
print('saved', OUT, 'chapters', cnt['ch'], 'footnotes', fn_counter[0])
