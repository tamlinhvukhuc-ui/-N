"""Ghép phần tiếng Việt FINAL REPORT, định dạng theo GRA497, đánh số lại Hình/Bảng, tạo mục lục.
Dùng: python3 build.py vn1.docx out.docx logo.png gxn.jpg mapping.json
"""
import sys, re, json, copy
import docx
from docx.shared import Pt, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

src, out, logo, gxn, mapout = sys.argv[1:6]
d = docx.Document(src)
body = d.element.body
W = lambda tag: qn('w:' + tag)


def ptext(el):
    return ''.join(x.text or '' for x in el.iter(W('t')))


def pstyle(el):
    ppr = el.find(W('pPr'))
    if ppr is not None and ppr.find(W('pStyle')) is not None:
        return ppr.find(W('pStyle')).get(W('val'))
    return ''


def get_ppr(el):
    ppr = el.find(W('pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr')
        el.insert(0, ppr)
    return ppr


def set_style(el, sid):
    ppr = get_ppr(el)
    ps = ppr.find(W('pStyle'))
    if ps is None:
        ps = OxmlElement('w:pStyle')
        ppr.insert(0, ps)
    ps.set(W('val'), sid)


def set_text(el, text):
    """Xoá mọi run/hyperlink, ghi lại một run."""
    for ch in list(el):
        if ch.tag != W('pPr'):
            el.remove(ch)
    r = OxmlElement('w:r')
    t = OxmlElement('w:t')
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    r.append(t)
    el.append(r)


def new_p(text='', style=None):
    p = OxmlElement('w:p')
    if style:
        set_style(p, style)
    if text:
        set_text(p, text)
    return p


def has_img(el):
    return any(True for _ in el.iter(W('drawing')))


els = [e for e in body.iterchildren() if e.tag != W('sectPr')]
txt = [ptext(e).strip() if e.tag == W('p') else None for e in els]


def find(pred, start=0):
    for i in range(start, len(els)):
        if els[i].tag == W('p') and pred(txt[i], pstyle(els[i])):
            return i
    raise KeyError


# ---------- 1. Mốc các phần ----------
i_toc = find(lambda t, s: s == 'Heading1' and t == 'MỤC LỤC')
i_lof = find(lambda t, s: s == 'Heading1' and t == 'DANH MỤC HÌNH')
i_lot = find(lambda t, s: s == 'Heading1' and t == 'DANH MỤC BẢNG')
i_abb = find(lambda t, s: s == 'Heading1' and t.startswith('DANH MỤC TỪ VIẾT TẮT'))
i_ch1 = find(lambda t, s: s == 'Heading1' and t.startswith('CHƯƠNG 01'))
i_ch6 = find(lambda t, s: t.startswith('CHƯƠNG 6'))
i_src = find(lambda t, s: t.startswith('https://bvhttdl.gov.vn'))
i_app = find(lambda t, s: s == 'Heading1' and t == 'PHỤ LỤC')

remove = set()
# bỏ nội dung mục lục / danh mục cũ (giữ tiêu đề)
remove.update(range(i_toc + 1, i_lof))
remove.update(range(i_lof + 1, i_lot))
remove.update(range(i_lot + 1, i_abb))
# trang bìa: bỏ 2 chip ảnh trắng (không thấy trên nền trắng)
for i in range(0, 3):
    if 'Bản sao của 2021-FPTU' in txt[i] or txt[i] == 'Untitled design.png':
        remove.add(i)
# tiêu đề rỗng và dòng trống thừa (ngoài trang bìa)
for i, e in enumerate(els):
    if e.tag != W('p') or i < 13:
        continue
    if not txt[i] and not has_img(e) and not list(e.iter(W('hyperlink'))):
        remove.add(i)

# ---------- 2. Ảnh bìa và Giấy xác nhận ----------
def picture_paragraph(path, width_cm):
    inline = d.part.new_pic_inline(path, Cm(width_cm), None)
    r = OxmlElement('w:r'); dr = OxmlElement('w:drawing'); dr.append(inline); r.append(dr)
    p = OxmlElement('w:p'); p.append(r)
    return p

for i in range(0, 3):
    if 'LOGO-TYPO' in txt[i]:
        pp = picture_paragraph(logo, 4.5)
        els[i].addprevious(pp)
        remove.add(i)
i_gxn = find(lambda t, s: t.startswith('GXN_page'))
pp = picture_paragraph(gxn, 15.5)
els[i_gxn].addprevious(pp)
remove.add(i_gxn)

# ---------- 3. Tiêu đề chương ----------
roman = {1: 'I', 2: 'II', 3: 'III', 4: 'IV', 5: 'V', 6: 'VI'}
for i, t in enumerate(txt):
    if t is None:
        continue
    m = re.match(r'^CHƯƠNG\s+0?(\d|[IVX]+)[\.:]\s*(.+)$', t)
    if m and pstyle(els[i]).startswith('Heading'):
        n = m.group(1)
        n = roman[int(n)] if n.isdigit() else n
        set_text(els[i], f'CHƯƠNG {n}. {m.group(2).strip()}')
        set_style(els[i], 'Heading1')
    if t.startswith('KẾT LUẬN CHƯƠNG 02'):
        set_text(els[i], 'Kết luận Chương II')
        set_style(els[i], 'Heading2')
    if t == 'Kết luận Chương III':
        set_style(els[i], 'Heading2')
    if t.startswith('“Thiên Linh Tranh Vũ” – Giải Lân Sư Rồng'):
        set_text(els[i], '“Thiên Linh Tranh Vũ” Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026')
    if t == '5.1 Kết quả đạt được':
        set_style(els[i], 'Heading2')

# chương 6: nâng mỗi cấp tiêu đề lên một bậc
for i in range(i_ch6 + 1, i_src):
    s = pstyle(els[i]) if els[i].tag == W('p') else ''
    m = re.match(r'Heading(\d)', s)
    if m and int(m.group(1)) > 1:
        set_style(els[i], f'Heading{int(m.group(1)) - 1}')

# tiêu đề mục đánh số nhưng đang là chữ thường
numpat = re.compile(r'^(\d+(?:\.\d+){1,3})\.?\s+(.{2,140})$')
for i in range(i_ch1, i_src):
    e = els[i]
    if e.tag != W('p') or i in remove:
        continue
    t = txt[i]
    s = pstyle(e)
    m = numpat.match(t or '')
    if m and not s.startswith('Heading') and len(t) < 150:
        lvl = m.group(1).count('.') + 1
        set_style(e, f'Heading{min(lvl, 4)}')

# chèn tiêu đề 4.5 còn thiếu
i_451 = find(lambda t, s: t.startswith('4.5.1 '))
if not any(re.match(r'^4\.5\s', t or '') for t in txt):
    j = i_451 - 1
    while txt[j] == '' and j > 0:
        j -= 1
    h = new_p('4.5 Vấn đề phát sinh và cách xử lý', 'Heading2')
    if txt[j].startswith('Quá trình triển khai dự án'):
        els[j].addprevious(h)
    else:
        els[i_451].addprevious(h)

# tiêu đề Tài liệu tham khảo
els[i_src].addprevious(new_p('TÀI LIỆU THAM KHẢO', 'Heading1'))

# ---------- 4. Xoá phần thừa ----------
for i in sorted(remove, reverse=True):
    body.remove(els[i])

# bỏ ngắt section bên trong (giữ section cuối)
for p in body.iter(W('p')):
    ppr = p.find(W('pPr'))
    if ppr is not None and ppr.find(W('sectPr')) is not None:
        ppr.remove(ppr.find(W('sectPr')))
# bỏ ngắt trang thủ công cũ
for br in list(body.iter(W('br'))):
    if br.get(W('type')) == 'page':
        br.getparent().remove(br)

# ---------- 5. Chú thích Hình / Bảng: đánh số lại ----------
cap_re = re.compile(r'\(?\s*(Hình|Bảng)\s*(\[số\]|X|\d+(?:\.\d+)?)\s*[\.:]\s*|Ảnh\s*\d+(?:\s*,\s*\d+)*\s*:\s*')
mapping = {'Hình': {}, 'Bảng': {}}
counters = {'Hình': 0, 'Bảng': 0}
captions = []  # (kind, new label, text, element)
paras = list(body.iter(W('p')))
start_body = None
for p in paras:
    if ptext(p).strip().startswith('CHƯƠNG I.'):
        start_body = p
        break
in_body = False
for p in paras:
    if p is start_body:
        in_body = True
    if not in_body:
        continue
    t = ptext(p)
    st = t.strip()
    if not st or len(st) > 320:
        continue
    links = list(p.findall(W('hyperlink')))
    m = cap_re.search(t)
    if not m:
        continue
    before = t[:m.start()].strip()
    if before and not links:
        continue  # nhắc tới hình/bảng giữa câu, không phải chú thích
    if before and links:
        # chú thích dính sau chip ảnh: chỉ nhận khi phần trước toàn là tên file ảnh
        if not re.fullmatch(r'[\s,]*((ảnh|Ảnh)[^,]*?\.(jpg|JPG|png|jpeg|webp|PNG|JPEG)[\s,]*)+', before.replace('\\', '').replace('\t', ' ')):
            continue
    kind = 'Hình' if m.group(0).lstrip('( ').startswith(('Hình', 'Ảnh')) else 'Bảng'
    counters[kind] += 1
    n = counters[kind]
    old = m.group(2) if m.group(1) else None
    if old and old not in ('[số]', 'X'):
        mapping[kind].setdefault(old, n)
    rest = t[m.end():].strip()
    if rest.endswith(')') and rest.count(')') > rest.count('('):
        rest = rest[:-1].strip()
    rest = re.sub(r'\s*\[Dòng thời gian:.*\]$', '', rest)
    rest = rest.rstrip('.')
    label = f'{kind} {n}. {rest}'
    if before and links:
        # tách: giữ chip ảnh ở đoạn cũ, chú thích thành đoạn mới
        for ch in list(p):
            if ch.tag == W('r'):
                p.remove(ch)
        cp = new_p(label)
        p.addnext(cp)
        target = cp
    else:
        set_text(p, label)
        target = p
    set_style(target, 'CaptionFig' if kind == 'Hình' else 'CaptionTab')
    captions.append((kind, label, target))

# chú thích bị dính nhãn mục con (bản gốc): tách ra
for ci, (k, l, el) in enumerate(captions):
    if l.endswith('Mục đích ngắn hạn Mục đích dài hạn (sau tháng 12/2026)'):
        nl = l.replace(' Mục đích dài hạn (sau tháng 12/2026)', '')
        set_text(el, nl)
        captions[ci] = (k, nl, el)
        sub = new_p('Mục đích dài hạn (sau tháng 12/2026)')
        for r in sub.iter(W('r')):
            rpr = r.find(W('rPr'))
            if rpr is None:
                rpr = OxmlElement('w:rPr'); r.insert(0, rpr)
            rpr.append(OxmlElement('w:b'))
        el.addnext(sub)

# ---------- 6. Sửa tham chiếu trong thân bài ----------
ref_re = re.compile(r'(Hình|Bảng)\s+(\d+(?:\.\d+)?)(?!\d)(?!\.\d)')
cap_set = set(id(c[2]) for c in captions)
unmapped = []
for p in body.iter(W('p')):
    if id(p) in cap_set:
        continue
    ts = list(p.iter(W('t')))
    full = ''.join(t.text or '' for t in ts)
    if not ref_re.search(full):
        continue
    # dựng bản thay thế trên toàn đoạn rồi chia lại vào các w:t theo vị trí
    pieces = []
    last = 0
    for m in ref_re.finditer(full):
        kind, old = m.group(1), m.group(2)
        if old in mapping[kind]:
            pieces.append((m.start(), m.end(), f'{kind} {mapping[kind][old]}'))
        else:
            unmapped.append(full[max(0, m.start() - 30):m.end() + 30])
    if not pieces:
        continue
    # áp từng thay thế từ cuối về đầu
    bounds = []
    pos = 0
    for t in ts:
        L = len(t.text or '')
        bounds.append((pos, pos + L, t))
        pos += L
    for s, e, rep in reversed(pieces):
        first = True
        for (a, b, t) in bounds:
            if b <= s or a >= e:
                continue
            tx = t.text or ''
            ls, le = max(s, a) - a, min(e, b) - a
            if first and a <= s:
                t.text = tx[:ls] + rep + tx[le:]
                first = False
            else:
                t.text = tx[:ls] + tx[le:]
            t.set(qn('xml:space'), 'preserve')

json.dump({'mapping': mapping, 'unmapped': unmapped,
           'captions': [(k, l) for k, l, _ in captions]}, open(mapout, 'w'), ensure_ascii=False, indent=1)

# ---------- 6b. Chương VI: đề mục chỉ đến cấp 3, cấp 4 chuyển thành gạch đầu dòng ----------
lvl4_re = re.compile(r'^\s*6\.\d+\.\d+\.\d+\.?\s+')
indent_els = []
def make_bullet(p, ilvl, num_id='9'):
    ppr = p.find(W('pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr'); p.insert(0, ppr)
    for x in ppr.findall(W('pStyle')) + ppr.findall(W('numPr')):
        ppr.remove(x)
    numpr = OxmlElement('w:numPr')
    il = OxmlElement('w:ilvl'); il.set(W('val'), str(ilvl)); numpr.append(il)
    ni = OxmlElement('w:numId'); ni.set(W('val'), num_id); numpr.append(ni)
    ppr.insert(0, numpr)
def bold_run(text, bold=True):
    r = OxmlElement('w:r')
    if bold:
        rpr = OxmlElement('w:rPr'); rpr.append(OxmlElement('w:b')); r.append(rpr)
    t = OxmlElement('w:t'); t.text = text; t.set(qn('xml:space'), 'preserve'); r.append(t)
    return r
in6 = False
in_item = False
for el in list(body.iterchildren()):
    if el.tag == W('tbl'):
        continue
    if el.tag != W('p'):
        continue
    st, t = pstyle(el), ptext(el).strip()
    if st == 'Heading1':
        if t.startswith('CHƯƠNG VI'):
            in6 = True; continue
        if in6:
            break
    if not in6:
        continue
    if st in ('Heading2', 'Heading3'):
        in_item = False
        continue
    if lvl4_re.match(t):
        rest = lvl4_re.sub('', t)
        for ch in list(el):
            if ch.tag != W('pPr'):
                el.remove(ch)
        if st == 'Heading4':
            el.append(bold_run(rest))
        else:
            m = re.match(r'^(.+?\.)\s+(.*)$', rest)
            if m:
                el.append(bold_run(m.group(1))); el.append(bold_run(' ' + m.group(2), bold=False))
            else:
                el.append(bold_run(rest, bold=False))
        make_bullet(el, 0)
        in_item = True
        continue
    if in_item:
        ppr = el.find(W('pPr'))
        if ppr is not None and ppr.find(W('numPr')) is not None:
            il = ppr.find(W('numPr')).find(W('ilvl'))
            if il is None:
                il = OxmlElement('w:ilvl'); ppr.find(W('numPr')).insert(0, il)
            il.set(W('val'), '1')
        elif t:
            indent_els.append(el)

# ---------- 7. Kiểu chữ ----------
styles = d.styles
from docx.enum.style import WD_STYLE_TYPE

def ensure_style(name, base='Normal'):
    try:
        return styles[name]
    except KeyError:
        s = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.base_style = styles[base]
        return s

def font_rpr(style, size, bold=None, italic=None):
    f = style.font
    f.name = 'Times New Roman'
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = docx.shared.RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(W('rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.insert(0, rf)
    for k in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        rf.set(W(k), 'Times New Roman')
    for k in ('asciiTheme', 'hAnsiTheme', 'cstheme', 'eastAsiaTheme'):
        if rf.get(W(k)) is not None:
            del rf.attrib[W(k)]

def para_fmt(style, align, before=0, after=0, double=True, keep_next=False, page_break=False):
    pf = style.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 2.0 if double else 1.0
    pf.keep_with_next = keep_next
    pf.page_break_before = page_break
    pf.first_line_indent = None

normal = styles['Normal']
font_rpr(normal, 12)
para_fmt(normal, WD_ALIGN_PARAGRAPH.JUSTIFY)
sizes = {1: 16, 2: 14, 3: 13, 4: 12}
for lv, sz in sizes.items():
    h = ensure_style(f'Heading {lv}')
    font_rpr(h, sz, bold=True, italic=(lv == 4))
    para_fmt(h, WD_ALIGN_PARAGRAPH.LEFT, before=12 if lv > 1 else 0, after=0, keep_next=True, page_break=(lv == 1))
cf = ensure_style('CaptionFig'); cf.name = 'Chú thích hình'
ct = ensure_style('CaptionTab'); ct.name = 'Chú thích bảng'
for s in (cf, ct):
    font_rpr(s, 12, italic=True)
    para_fmt(s, WD_ALIGN_PARAGRAPH.CENTER, keep_next=(s is ct))
tocs = ensure_style('TOCTitle'); tocs.name = 'Tiêu đề mục lục'
font_rpr(tocs, 16, bold=True)
para_fmt(tocs, WD_ALIGN_PARAGRAPH.CENTER, page_break=True)
toc_ids = {}
for lv in (1, 2, 3):
    s = ensure_style(f'TOC {lv}') if f'TOC {lv}' in [x.name for x in styles] else ensure_style(f'toc {lv}')
    font_rpr(s, 12, bold=(lv == 1))
    para_fmt(s, WD_ALIGN_PARAGRAPH.LEFT, double=False, after=6)
    s.paragraph_format.left_indent = Cm(0.6 * (lv - 1))
    toc_ids[lv] = s.style_id
lst = ensure_style('ListFig'); lst.name = 'Danh mục hình bảng'
font_rpr(lst, 12)
para_fmt(lst, WD_ALIGN_PARAGRAPH.LEFT, double=False, after=6)

# tiêu đề Mục lục/Danh mục: không vào mục lục
for p in body.iter(W('p')):
    if ptext(p).strip() in ('MỤC LỤC', 'DANH MỤC HÌNH', 'DANH MỤC BẢNG') and pstyle(p) == 'Heading1':
        set_style(p, 'TOCTitle')

# chuẩn hoá từng đoạn và từng run
def clean_runs(p, size_half=None):
    for r in p.iter(W('r')):
        rpr = r.find(W('rPr'))
        if rpr is None:
            continue
        for tag in ('rFonts', 'sz', 'szCs', 'color', 'highlight', 'shd', 'rStyle'):
            x = rpr.find(W(tag))
            if x is not None:
                rpr.remove(x)
        if size_half:
            sz = OxmlElement('w:sz'); sz.set(W('val'), str(size_half)); rpr.append(sz)
    for r in p.iter(W('r')):
        rpr = r.find(W('rPr'))
        if size_half and rpr is None:
            rpr = OxmlElement('w:rPr'); r.insert(0, rpr)
            sz = OxmlElement('w:sz'); sz.set(W('val'), str(size_half)); rpr.append(sz)

def clean_ppr(p, keep_ind):
    ppr = p.find(W('pPr'))
    if ppr is None:
        return
    for tag in ('spacing', 'jc', 'pageBreakBefore', 'keepNext'):
        x = ppr.find(W(tag))
        if x is not None:
            ppr.remove(x)
    if not keep_ind:
        x = ppr.find(W('ind'))
        if x is not None:
            ppr.remove(x)
    rpr = ppr.find(W('rPr'))
    if rpr is not None:
        ppr.remove(rpr)

def set_para(p, align=None, single=False):
    ppr = get_ppr(p)
    if single:
        sp = OxmlElement('w:spacing'); sp.set(W('line'), '240'); sp.set(W('lineRule'), 'auto')
        sp.set(W('before'), '0'); sp.set(W('after'), '0')
        ppr.append(sp)
    if align:
        jc = OxmlElement('w:jc'); jc.set(W('val'), align); ppr.append(jc)
    # pPr con phải đúng thứ tự schema: đưa pStyle lên đầu
    ps = ppr.find(W('pStyle'))
    if ps is not None:
        ppr.remove(ps); ppr.insert(0, ps)
    order = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
             'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange']
    kids = sorted(list(ppr), key=lambda k: order.index(k.tag.split('}')[1]) if k.tag.split('}')[1] in order else 99)
    for k in kids:
        ppr.remove(k)
    for k in kids:
        ppr.append(k)

cover_end = None
for p in body.iter(W('p')):
    if ptext(p).strip() == 'APPROVAL SHEET':
        cover_end = p
        break
in_cover = True
for p in list(body.iterchildren()):
    if p is cover_end:
        in_cover = False
    if p.tag == W('tbl'):
        for cp in p.iter(W('p')):
            numpr = cp.find(W('pPr')) is not None and cp.find(W('pPr')).find(W('numPr')) is not None
            clean_ppr(cp, keep_ind=numpr)
            clean_runs(cp, size_half=22)
            set_para(cp, align='left', single=True)
        continue
    if p.tag != W('p'):
        continue
    s = pstyle(p)
    numpr = p.find(W('pPr')) is not None and p.find(W('pPr')).find(W('numPr')) is not None
    clean_ppr(p, keep_ind=numpr)
    clean_runs(p)
    if s.startswith('Heading') or s.startswith('Caption') or s == 'TOCTitle':
        if s.startswith('Heading') or s == 'TOCTitle':
            for r in p.iter(W('r')):
                rpr = r.find(W('rPr'))
                if rpr is not None:
                    for tag in ('b', 'i'):
                        x = rpr.find(W(tag))
                        if x is not None:
                            rpr.remove(x)
        set_para(p)
        continue
    if in_cover:
        set_para(p, align='center')
        continue
    if has_img(p) or (list(p.iter(W('hyperlink'))) and not ptext(p).strip().startswith(('Đường dẫn', 'http'))
                      and len(ptext(p)) < 400 and re.search(r'\.(jpg|png|JPG|jpeg)', ptext(p))):
        set_para(p, align='center', single=has_img(p))
        continue
    set_para(p)

# đoạn văn nằm dưới một gạch đầu dòng ở Chương VI: thụt lề theo chữ của gạch đầu dòng
for el in indent_els:
    ppr = el.find(W('pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr'); el.insert(0, ppr)
    ind = ppr.find(W('ind'))
    if ind is None:
        ind = OxmlElement('w:ind'); ppr.append(ind)
    ind.set(W('left'), '720'); ind.set(W('firstLine'), '0')

# bảng: độ rộng theo trang
for tbl in body.iter(W('tbl')):
    tblpr = tbl.find(W('tblPr'))
    if tblpr is None:
        continue
    tw = tblpr.find(W('tblW'))
    if tw is None:
        tw = OxmlElement('w:tblW'); tblpr.append(tw)
    tw.set(W('w'), '5000'); tw.set(W('type'), 'pct')
    ind = tblpr.find(W('tblInd'))
    if ind is not None:
        tblpr.remove(ind)

# ---------- 8. Mục lục, danh mục ----------
def toc_field(instr, placeholder):
    """Trường TOC (Word/LibreOffice cập nhật được)."""
    ps = []
    p1 = OxmlElement('w:p'); set_style(p1, 'TOC1')
    r = OxmlElement('w:r'); fc = OxmlElement('w:fldChar'); fc.set(W('fldCharType'), 'begin'); fc.set(W('dirty'), 'true'); r.append(fc); p1.append(r)
    r = OxmlElement('w:r'); it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = f' {instr} '; r.append(it); p1.append(r)
    r = OxmlElement('w:r'); fc = OxmlElement('w:fldChar'); fc.set(W('fldCharType'), 'separate'); r.append(fc); p1.append(r)
    r = OxmlElement('w:r'); t = OxmlElement('w:t'); t.text = placeholder; r.append(t); p1.append(r)
    r = OxmlElement('w:r'); fc = OxmlElement('w:fldChar'); fc.set(W('fldCharType'), 'end'); r.append(fc); p1.append(r)
    return [p1]

# bỏ dấu "\\" thừa trong tên file ảnh
for t in body.iter(W('t')):
    if t.text and '\\' in t.text and re.search(r'\.(png|jpg|JPG|jpeg|webp)', t.text):
        t.text = t.text.replace('\\', '')
# không để email, số điện thoại trong bản chia sẻ
for t in body.iter(W('t')):
    if t.text and ('@gmail' in t.text or 'Hotline' in t.text):
        t.text = re.sub(r'\s*📩 Email: \S+@\S+', ' 📩 Email: [đã ẩn]', t.text)
        t.text = re.sub(r'\s*📞 Hotline: [\d .]+\(Trưởng dự án: [^)]*\)', ' 📞 Hotline: [đã ẩn]', t.text)
# số mục: "1.1." -> "1.1" cho thống nhất
for p in body.iter(W('p')):
    if pstyle(p).startswith('Heading'):
        ts = [t for t in p.iter(W('t')) if t.text]
        if ts:
            ts[0].text = re.sub(r'^(\s*\d+(?:\.\d+)+)\.(\s)', r'\1\2', ts[0].text)
pages = json.load(open(sys.argv[6])) if len(sys.argv) > 6 and sys.argv[6] else None
entries_out = sys.argv[7] if len(sys.argv) > 7 else None
# các mục cho mục lục: Heading 1-3 (và tiêu đề danh mục) theo thứ tự
toc_items = []
seen_toc = False
for p in body.iter(W('p')):
    st = pstyle(p)
    t = ptext(p).strip()
    if st == 'TOCTitle' and t == 'MỤC LỤC':
        seen_toc = True
        continue
    lvl = None
    if st == 'TOCTitle' or st == 'Heading1':
        lvl = 1
    elif st == 'Heading2':
        lvl = 2
    elif st == 'Heading3':
        lvl = 3
    if lvl and t and t != 'APPROVAL SHEET' and (st != 'TOCTitle' or seen_toc):
        toc_items.append((lvl, t, p))
entries = [{'k': 'toc', 'l': l, 't': t} for l, t, _ in toc_items] + \
          [{'k': 'fig', 't': l} for k, l, _ in captions if k == 'Hình'] + \
          [{'k': 'tab', 't': l} for k, l, _ in captions if k == 'Bảng']
if entries_out:
    json.dump(entries, open(entries_out, 'w'), ensure_ascii=False, indent=0)
pg = iter(pages) if pages else None

def bookmark(p, name, bid):
    bs = OxmlElement('w:bookmarkStart'); bs.set(W('id'), str(bid)); bs.set(W('name'), name)
    be = OxmlElement('w:bookmarkEnd'); be.set(W('id'), str(bid))
    ppr = p.find(W('pPr'))
    if ppr is not None:
        ppr.addnext(bs)
    else:
        p.insert(0, bs)
    p.append(be)

def entry_p(text, style, anchor_name, page):
    p = OxmlElement('w:p'); set_style(p, style)
    h = OxmlElement('w:hyperlink'); h.set(W('anchor'), anchor_name); h.set(W('history'), '1')
    for part in (text, '\t', str(page) if page else ''):
        r = OxmlElement('w:r')
        if part == '\t':
            r.append(OxmlElement('w:tab'))
        else:
            tt = OxmlElement('w:t'); tt.text = part; tt.set(qn('xml:space'), 'preserve'); r.append(tt)
        h.append(r)
    p.append(h)
    return p

def fld_run(kind, instr=None):
    r = OxmlElement('w:r')
    if kind == 'instr':
        x = OxmlElement('w:instrText'); x.set(qn('xml:space'), 'preserve'); x.text = instr
    else:
        x = OxmlElement('w:fldChar'); x.set(W('fldCharType'), kind)
    r.append(x)
    return r

def wrap_field(ps, instr):
    first, last = ps[0], ps[-1]
    ppr = first.find(W('pPr'))
    pos = list(first).index(ppr) + 1 if ppr is not None else 0
    for j, r in enumerate([fld_run('begin'), fld_run('instr', f' {instr} '), fld_run('separate')]):
        first.insert(pos + j, r)
    last.append(fld_run('end'))

bid = 9000
toc_ps = []
for n, (lvl, t, hp) in enumerate(toc_items):
    name = f'_Toc{100000 + n}'
    bookmark(hp, name, bid); bid += 1
    toc_ps.append(entry_p(t, toc_ids[lvl], name, next(pg) if pg else None))
fig_ps, tab_ps = [], []
for k, l, cp in captions:
    name = f'_Ref{200000 + len(fig_ps) + len(tab_ps)}'
    bookmark(cp, name, bid); bid += 1
    (fig_ps if k == 'Hình' else tab_ps).append((l, name))
fig_ps = [entry_p(l, 'ListFig', nm, next(pg) if pg else None) for l, nm in fig_ps]
tab_ps = [entry_p(l, 'ListFig', nm, next(pg) if pg else None) for l, nm in tab_ps]
wrap_field(toc_ps, 'TOC \\o "1-3" \\h \\z \\u')
for p in body.iter(W('p')):
    t = ptext(p).strip()
    if pstyle(p) == 'TOCTitle':
        group = {'MỤC LỤC': toc_ps, 'DANH MỤC HÌNH': fig_ps, 'DANH MỤC BẢNG': tab_ps}.get(t)
        if group:
            anchor = p
            for q in group:
                anchor.addnext(q); anchor = q

# dấu chấm dẫn và tab phải cho danh mục
lf = styles['Danh mục hình bảng']
tabs = OxmlElement('w:tabs'); tab = OxmlElement('w:tab')
tab.set(W('val'), 'right'); tab.set(W('leader'), 'dot'); tab.set(W('pos'), str(int((21 - 5.08) / 2.54 * 1440)))
tabs.append(tab)
lppr = lf.element.get_or_add_pPr(); lppr.append(tabs)
for lv in (1, 2, 3):
    tp = styles[[x.name for x in styles if x.style_id == toc_ids[lv]][0]].element.get_or_add_pPr()
    tp.append(copy.deepcopy(tabs))
lf.paragraph_format.left_indent = Cm(1.5)
lf.paragraph_format.first_line_indent = Cm(-1.5)

# ---------- 9. Trang, lề, số trang ----------
sec = d.sections[-1]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
for side in ('left_margin', 'right_margin', 'top_margin', 'bottom_margin'):
    setattr(sec, side, Cm(2.54))
sec.different_first_page_header_footer = True
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
for ch in list(fp._p):
    if ch.tag != W('pPr'):
        fp._p.remove(ch)
for kind, val in (('begin', None), ('instr', ' PAGE '), ('separate', None), ('t', '1'), ('end', None)):
    r = OxmlElement('w:r')
    if kind == 'instr':
        x = OxmlElement('w:instrText'); x.set(qn('xml:space'), 'preserve'); x.text = val
    elif kind == 't':
        x = OxmlElement('w:t'); x.text = val
    else:
        x = OxmlElement('w:fldChar'); x.set(W('fldCharType'), kind)
    r.append(x); fp._p.append(r)
fp.style = styles['Normal']
# bỏ header/footer cũ ở các phần khác (đã gộp 1 section)
# sắp lại thứ tự phần tử trong w:pPr theo schema (Word kén thứ tự)
PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
             'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange']
rank = {W(n): i for i, n in enumerate(PPR_ORDER)}
for root in [d.element] + [d.styles.element]:
    for ppr in root.iter(W('pPr')):
        kids = list(ppr)
        srt = sorted(kids, key=lambda k: rank.get(k.tag, 99))
        if srt != kids:
            for k in kids:
                ppr.remove(k)
            for k in srt:
                ppr.append(k)
d.save(out)
print('captions', counters, 'unmapped', len(unmapped))
