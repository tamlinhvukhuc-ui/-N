"""Dựng bản FINAL REPORT (Tiếng Việt) từ nội dung tab đầu của file Drive.

Nguồn chuẩn: PDF "FINAL_REPORT_1.pdf" do người phụ trách chỉ định là bản chính. Nội dung chương được lấy từ
bản xuất docx của cùng file (tab đầu), đối chiếu với PDF ở tiêu đề và đoạn văn.

Đầu ra: trang bìa (mẫu Appendix A), Approval Sheet, Tóm tắt, Lời cảm ơn, Mục lục, Danh mục hình, Danh mục bảng,
Danh mục từ viết tắt, Chương I–VI (đánh số Bảng/Hình lại theo chương), Tài liệu tham khảo (bản nháp),
Phụ lục (danh mục). Định dạng GRA497: TNR 12, giãn dòng đôi, lề 2,54 cm, số trang giữa cuối trang.

Hai lượt: lượt 1 để trống số trang; sau khi xuất PDF, lệnh `locate` đọc số trang thật; lượt 2 điền vào mục lục.

Dùng:
  python3 -I build_v3.py build fr.docx out.docx meta.json [pages.json]
  python3 -I build_v3.py locate out.pdf meta.json pages.json
"""
import os, sys, re, json, copy, subprocess
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

W = lambda t: qn('w:' + t)
XS = '{http://www.w3.org/XML/1998/namespace}space'
FONT = 'Times New Roman'
TEXT_W = 9026  # twip: khổ A4 11906 trừ hai lề 1440
ROMAN = {'I': 1, 'II': 2, 'III': 3, 'IV': 4, 'V': 5, 'VI': 6}
sys.path.insert(0, '/home/user/-N/src/final-report')
import tengiai  # noqa: E402

CAP_RE = re.compile(r'^(\s*)(Bảng|Hình)\s+(\d+(?:\.(?:\d+|x))?)\.(?=\s|$)')
REF_RE = re.compile(r'\b(Bảng|Hình)\s+(\d+(?:\.\d+)?)(?:(\s*[–-]\s*)(\d+(?:\.\d+)?))?\b')


def txt(el):
    return ''.join(x.text or '' for x in el.iter(W('t')))


def S(el):
    return txt(el).strip()


def style(p):
    ppr = p.find(W('pPr'))
    if ppr is None or ppr.find(W('pStyle')) is None:
        return ''
    return ppr.find(W('pStyle')).get(W('val'))


def norm(s):
    return re.sub(r'[\W_]+', '', s.lower())


# ---------- chữ: tên giải, nhãn tiếng Anh, câu nhạy cảm, cụm bị cấm ----------
PROT = re.compile(r'(?:(?:[Gg]iải|GIẢI)(?: đấu)? )?["“]?Thiên Linh Tranh Vũ["”]?\s*(?:[|–-]\s*)?Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng [Ll]ần thứ I [Nn]ăm 2026')
PROTU = re.compile(r'(?:GIẢI )?["“]?THIÊN LINH TRANH VŨ["”]?\s*(?:[|–-]\s*)?GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026')
FULLC = '“Thiên Linh Tranh Vũ” Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
FULLU = '“THIÊN LINH TRANH VŨ” GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026'


def name(s):
    s = PROT.sub('\x02', s)
    s = PROTU.sub('\x03', s)
    s = tengiai.apply(s)
    s = s.replace(tengiai.FULL, FULLC).replace(tengiai.FULL_UP, FULLU)
    return s.replace('\x02', FULLC).replace('\x03', FULLU)


LABELS = [('Implementation', 'Triển khai'), ('Participants', 'Thành phần tham dự'),
          ('Representatives of Stakeholders:', 'Đại diện các bên liên quan:'), ('Invited Guests:', 'Khách mời:'),
          ('Offline Communication Activities', 'Hoạt động truyền thông offline'),
          ('Online Communication Activities', 'Hoạt động truyền thông online')]
SENS = [
    ('Biến động từ các bên liên quan: Liên đoàn Lân Sư Rồng, vốn được kỳ vọng là đơn vị bảo trợ chuyên môn, gặp bất ổn trong nội bộ.',
     'Thay đổi từ các bên liên quan: Liên đoàn Lân Sư Rồng, vốn được kỳ vọng là đơn vị bảo trợ chuyên môn, chưa thể đứng ra bảo trợ với tư cách đơn vị.'),
    ('góp phần xóa bỏ định kiến về bộ môn', 'mang đến cho công chúng một góc nhìn mới về bộ môn'),
]
HITS = {'name': 0, 'label': 0, 'sens': 0, 'ch6': 0}
DROPPED = [0]


# Liên hệ cá nhân/đường dây không đưa vào tài liệu công khai (quy tắc dự án)
CONTACT_EMAIL = re.compile(r'\b[\w.+-]+@[\w-]+(?:\.[\w-]+)+\b')
CONTACT_PHONE = re.compile(r'(?<![\d/])0\d{9,10}(?!\d)')


def fix_node(t):
    s = t.text
    if not s:
        return
    n = s
    if 'Tranh Vũ' in n or 'TRANH VŨ' in n:
        n = name(n)
    for o, nw in LABELS:
        if o in n and (n.strip() == o or o.endswith(':') or 'Communication' in o):
            n = n.replace(o, nw)
            HITS['label'] += 1
    for o, nw in SENS:
        if o in n:
            n = n.replace(o, nw)
            HITS['sens'] += 1
    n = CONTACT_EMAIL.sub('[đã ẩn]', n)
    n = CONTACT_PHONE.sub('[đã ẩn]', n)
    if 'Online Communication Activities Dự án' in n:
        n = n.replace('Online Communication Activities Dự án', 'Hoạt động truyền thông online: Dự án')
    if n != s:
        HITS['name'] += 1 if ('Tranh Vũ' in s or 'TRANH VŨ' in s) and n != s else 0
        t.text = n
        t.set(XS, 'preserve')


def replace_in_para(p, pattern, fn):
    """Thay theo regex trên toàn đoạn, kể cả khi chữ tách qua nhiều run. Trả về số lần khớp."""
    nodes = list(p.iter(W('t')))
    if not nodes:
        return 0
    texts = [t.text or '' for t in nodes]
    joined = ''.join(texts)
    ms = list(re.finditer(pattern, joined))
    if not ms:
        return 0
    bounds, pos = [], 0
    for s in texts:
        bounds.append((pos, pos + len(s)))
        pos += len(s)
    newt = list(texts)
    for m in reversed(ms):
        a, b = m.start(), m.end()
        r = fn(m)
        first = True
        for idx, (s0, s1) in enumerate(bounds):
            lo, hi = max(a, s0), min(b, s1)
            if lo >= hi:
                continue
            ls, le = lo - s0, hi - s0
            if first:
                newt[idx] = newt[idx][:ls] + r + newt[idx][le:]
                first = False
            else:
                newt[idx] = newt[idx][:ls] + newt[idx][le:]
    for t, s in zip(nodes, newt):
        if t.text != s:
            t.text = s
            t.set(XS, 'preserve')
    return len(ms)


# ---------- định dạng ----------
def set_font(rpr, size, bold=False, italic=False, color='000000'):
    rf = rpr.find(W('rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.insert(0, rf)
    for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        rf.set(W(a), FONT)
    for tag in ('b', 'bCs', 'i', 'iCs', 'sz', 'szCs', 'color'):
        for e in rpr.findall(W(tag)):
            rpr.remove(e)
    kids = []
    if bold:
        kids += [OxmlElement('w:b'), OxmlElement('w:bCs')]
    if italic:
        kids += [OxmlElement('w:i'), OxmlElement('w:iCs')]
    # thêm sau rFonts theo thứ tự schema
    pos = list(rpr).index(rf) + 1
    for k in kids:
        rpr.insert(pos, k)
        pos += 1
    for tag in ('sz', 'szCs'):
        e = OxmlElement('w:' + tag)
        e.set(W('val'), str(size))
        rpr.append(e)
    if color:
        e = OxmlElement('w:color')
        e.set(W('val'), color)
        rpr.append(e)


def set_ppr(p, line, jc, before=0, after=0, keep_next=False, page_break=False, tabs=None, ind=None):
    ppr = p.find(W('pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr')
        p.insert(0, ppr)
    for child in list(ppr):
        if child.tag not in (W('pStyle'), W('rPr')):
            ppr.remove(child)
    order = []
    if keep_next:
        order.append(OxmlElement('w:keepNext'))
    if page_break:
        order.append(OxmlElement('w:pageBreakBefore'))
    if tabs:
        tb = OxmlElement('w:tabs')
        for val, pos, leader in tabs:
            tab = OxmlElement('w:tab')
            tab.set(W('val'), val)
            if leader:
                tab.set(W('leader'), leader)
            tab.set(W('pos'), str(pos))
            tb.append(tab)
        order.append(tb)
    sp = OxmlElement('w:spacing')
    sp.set(W('before'), str(before))
    sp.set(W('after'), str(after))
    sp.set(W('line'), str(line))
    sp.set(W('lineRule'), 'auto')
    order.append(sp)
    if ind:
        ie = OxmlElement('w:ind')
        for k, v in ind.items():
            ie.set(W(k), str(v))
        order.append(ie)
    jc_e = OxmlElement('w:jc')
    jc_e.set(W('val'), jc)
    order.append(jc_e)
    anchor = ppr.find(W('pStyle'))
    pos = (list(ppr).index(anchor) + 1) if anchor is not None else 0
    for k in order:
        ppr.insert(pos, k)
        pos += 1
    rp = ppr.find(W('rPr'))
    if rp is not None:
        ppr.remove(rp)
        ppr.append(rp)


def runs_fmt(p, size, bold=False, italic=False, color='000000'):
    for r in p.iter(W('r')):
        rpr = r.find(W('rPr'))
        if rpr is None:
            rpr = OxmlElement('w:rPr')
            r.insert(0, rpr)
        set_font(rpr, size, bold=bold, italic=italic, color=color)
    ppr = p.find(W('pPr'))
    if ppr is not None:
        rp = ppr.find(W('rPr'))
        if rp is None:
            rp = OxmlElement('w:rPr')
            ppr.append(rp)
        set_font(rp, size, bold=bold, italic=italic, color=color)


def mk_par(text, size, bold=False, italic=False, jc='both', line=480, before=0, after=0,
           page_break=False, keep_next=False, tabs=None, ind=None):
    p = OxmlElement('w:p')
    p.append(OxmlElement('w:pPr'))
    parts = text.split('\t') if text else []
    for i, part in enumerate(parts):
        if i > 0:
            r = OxmlElement('w:r')
            r.append(OxmlElement('w:rPr'))
            r.append(OxmlElement('w:tab'))
            p.append(r)
        if part:
            r = OxmlElement('w:r')
            r.append(OxmlElement('w:rPr'))
            t = OxmlElement('w:t')
            t.set(XS, 'preserve')
            t.text = part
            r.append(t)
            p.append(r)
    set_ppr(p, line, jc, before=before, after=after, keep_next=keep_next, page_break=page_break, tabs=tabs, ind=ind)
    runs_fmt(p, size, bold=bold, italic=italic)
    return p


def is_chap_head(el):
    """Tiêu đề chương (CHƯƠNG I., CHƯƠNG 6. ...), không phụ thuộc kiểu đoạn trong nguồn."""
    if el.tag != W('p'):
        return False
    t = S(el).strip()
    return len(t) < 120 and bool(re.match(r'^CHƯƠNG\s+([IVX]+|\d+)\.', t))


NUM_HEAD = re.compile(r'^(\d+(?:\.\d+)+)\s+(?=\S)')


def num_level(el):
    """Cấp tiêu đề theo số mục (2.5.2.3 -> 4), chỉ với đoạn ngắn bắt đầu bằng chữ hoa."""
    if el.tag != W('p'):
        return None
    t = S(el).strip()
    m = NUM_HEAD.match(t)
    if not m or len(t) > 120 or t[-1] in '.,;:' or not t[m.end():m.end() + 1].isupper():
        return None
    return min(m.group(1).count('.') + 1, 4)


def classify(p):
    s = style(p)
    t = txt(p)
    if is_chap_head(p):
        return 'H1'
    nl = num_level(p)
    if nl:
        return 'H%d' % nl
    if s == 'Heading1':
        return 'H1'
    if s == 'Heading2':
        return 'H2'
    if s == 'Heading3':
        return 'H3'
    if s == 'Heading4':
        return 'H4'
    if CAP_RE.match(t):
        return 'CAP'
    if p.find('.//' + W('drawing')) is not None or p.find('.//' + W('pict')) is not None:
        return 'IMG'
    return 'BODY'


def format_para(p):
    k = classify(p)
    if k == 'H1':
        set_ppr(p, 480, 'left', before=0, after=240, keep_next=True, page_break=True)
        runs_fmt(p, 32, bold=True)
    elif k == 'H2':
        set_ppr(p, 480, 'left', keep_next=True)
        runs_fmt(p, 28, bold=True)
    elif k == 'H3':
        set_ppr(p, 480, 'left', keep_next=True)
        runs_fmt(p, 26, bold=True)
    elif k == 'H4':
        set_ppr(p, 480, 'left', keep_next=True)
        runs_fmt(p, 24, bold=True)
    elif k == 'CAP':
        set_ppr(p, 480, 'center')
        runs_fmt(p, 24, italic=True)
    elif k == 'IMG':
        set_ppr(p, 240, 'center', before=120, after=120, keep_next=True)
        runs_fmt(p, 24)
    else:
        set_ppr(p, 480, 'both')
        runs_fmt(p, 24)


def format_table(tbl):
    for p in tbl.iter(W('p')):
        set_ppr(p, 240, 'left')
        runs_fmt(p, 22)
    tblpr = tbl.find(W('tblPr'))
    if tblpr is not None and tblpr.find(W('jc')) is None:
        jc = OxmlElement('w:jc')
        jc.set(W('val'), 'center')
        tblpr.append(jc)



EN_WORDS = set('the and of to in is are for with on by as an be this that from or at which its their was were have has it into also will can our we they these those such each per both not but than more most over under across during after before between through within about'.split())
VI_CHARS = re.compile(r'[ăâđêôơưàáạảãèéẹẻẽìíịỉĩòóọỏõùúụủũỳýỵỷỹắằẳẵặấầẩẫậếềểễệốồổỗộớờởỡợứừửữựĂÂĐÊÔƠƯ]')


def is_en(s):
    s = s.strip()
    if not s or VI_CHARS.search(s):
        return False
    w = re.findall(r'[A-Za-z]+', s.lower())
    if len(w) < 3:
        return False
    return sum(1 for x in w if x in EN_WORDS) / len(w) > 0.15


def el_en(el):
    """Đoạn hoặc bảng tiếng Anh (bản song ngữ trong tab nguồn): bỏ khi dựng bản tiếng Việt."""
    if el.tag == W('p'):
        return is_en(txt(el))
    cells = [txt(c) for c in el.iter(W('tc'))]
    cells = [c for c in cells if c.strip()]
    if not cells:
        return False
    return sum(1 for c in cells if is_en(c)) / len(cells) > 0.5


def para_list(el):
    return [el] if el.tag == W('p') else list(el.iter(W('p')))


def pnorm(s):
    return re.sub(r'[\W_]+', '', s.lower())


def in_pdf(s, pdfn):
    """Đoạn có trong bản PDF gốc (so khớp không phân biệt khoảng trắng, dấu câu, hoa thường)."""
    n = pnorm(s)
    if len(n) < 3:
        return False
    return n[:50] in pdfn if len(n) >= 25 else n in pdfn


PDF_TOKENS = [None]


def row_keep(tr):
    """Dòng bảng giữ lại nếu phần lớn từ của dòng có trong bản PDF gốc."""
    words = []
    for c in tr.iter(W('tc')):
        words += re.findall(r'\w{2,}', txt(c).lower())
    if not words:
        return False
    return sum(w in PDF_TOKENS[0] for w in words) / len(words) >= 0.7


def prune_table(tbl):
    """Bỏ các dòng bảng không có trong PDF gốc. Trả về True nếu bảng còn dòng nào."""
    rows = list(tbl.iter(W('tr')))
    kept = [r for r in rows if row_keep(r)]
    for r in rows:
        if r not in kept:
            r.getparent().remove(r)
    return bool(kept)


def keep_pdf(seq, pdfn):
    """Giữ phần tử có nội dung trong bản PDF gốc; bỏ phần còn lại (tiếng Anh, bản cũ)."""
    flags = []
    for el in seq:
        if el.tag == W('p'):
            s = txt(el)
            if el.find('.//' + W('drawing')) is not None:
                flags.append(None)  # hình: quyết định theo chú thích ngay sau
            elif not s.strip():
                flags.append(None)
            elif style(el).startswith('Heading'):
                flags.append(in_pdf(s, pdfn) or bool(VI_CHARS.search(s)))
            else:
                flags.append(in_pdf(s, pdfn))
        else:
            flags.append(prune_table(el))
    out = []
    for i, el in enumerate(seq):
        f = flags[i]
        if f is None:
            if el.tag == W('p') and el.find('.//' + W('drawing')) is not None:
                j = i + 1
                while j < len(seq) and seq[j].tag == W('p') and not txt(seq[j]).strip() and flags[j] is None:
                    j += 1
                f = bool(j < len(seq) and flags[j])
            else:
                # đoạn trống: giữ nếu đoạn trước được giữ (giữ khoảng cách trong khối đã giữ)
                f = bool(out) and out[-1] is not None and out[-1][1]
        out.append((el, f))
    return [el for el, f in out if f]


def chapter_of(el, chap):
    if is_chap_head(el):
        m = re.match(r'^CHƯƠNG\s+([IVX]+|\d+)\.', S(el))
        if m:
            key = m.group(1)
            return ROMAN[key] if key in ROMAN else int(key)
    return chap


# ---------- dựng ----------
def build(src, out, meta_out, pages, pdf_txt=None):
    d = docx.Document(src)
    body = d.element.body
    E = list(body.iterchildren())
    SECT = body.find(W('sectPr'))

    def first(pred, start=0):
        for i in range(start, len(E)):
            if pred(E[i]):
                return i
        raise SystemExit('không tìm thấy mốc')

    i_cov = first(lambda e: S(e).startswith('Tam Linh Vũ Khúc – Communication'))
    i_fall = first(lambda e: S(e).startswith('FALL 2026'), i_cov)
    cover_src = [S(E[i]) for i in range(i_cov, i_fall + 1) if E[i].tag == W('p') and S(E[i])]
    members = [x for x in cover_src if re.search(r' – HS\d+$', x)]
    supervisors = [x for x in cover_src if x.startswith('Giảng viên hướng dẫn')]
    title = cover_src[0]
    assert len(members) == 4 and supervisors, 'bìa không đúng mẫu nguồn'

    i_appr = first(lambda e: S(e) == 'APPROVAL SHEET')
    i_tom = first(lambda e: S(e).startswith('TÓM TẮT DỰ ÁN'), i_appr)
    i_loi = first(lambda e: S(e) == 'LỜI CẢM ƠN', i_tom)
    i_muc = first(lambda e: S(e) == 'MỤC LỤC', i_loi)
    i_tva = first(lambda e: S(e) == 'DANH MỤC TỪ VIẾT TẮT', i_muc)
    assert E[i_tva + 1].tag == W('tbl'), 'bảng từ viết tắt đổi vị trí'
    i_chI = first(lambda e: S(e).startswith('CHƯƠNG I. GIỚI THIỆU'), i_tva)
    i_pl = first(lambda e: S(e) == 'PHỤ LỤC', i_chI)
    # cuối phần phụ lục của tab nguồn = đầu bản tab B (bìa cũ), nơi bắt đầu bản sao cũ
    i_end = first(lambda e: S(e).startswith('Tam Linh Vũ Khúc – Communication'), i_pl)

    raw_pdf = open(pdf_txt, encoding='utf-8').read() if pdf_txt else ''
    pdfn = pnorm(raw_pdf) if pdf_txt else None
    PDF_TOKENS[0] = set(re.findall(r'\w{2,}', raw_pdf.lower()))

    def keep(seq):
        seq = [e for e in seq if not el_en(e)]
        return keep_pdf(seq, pdfn) if pdfn else seq

    def strip_tail(seq):
        # bỏ đoạn rỗng cuối khối (tránh trang trống khi ngắt trang)
        seq = list(seq)
        while seq and seq[-1].tag == W('p') and not txt(seq[-1]).strip() \
                and seq[-1].find('.//' + W('drawing')) is None:
            seq.pop()
        return seq

    summary = strip_tail(keep(E[i_tom:i_loi]))
    loi = strip_tail(keep(E[i_loi:i_muc]))
    tva_head, tva_tbl = E[i_tva], E[i_tva + 1]
    chapters = strip_tail(keep(E[i_chI:i_pl]))
    appendix = strip_tail(keep(E[i_pl:i_end]))
    DROPPED[0] = sum(1 for e in E[i_chI:i_pl] if el_en(e))

    # ----- chữ -----
    for el in summary + loi + chapters + appendix:
        for t in el.iter(W('t')):
            fix_node(t)
    for el in chapters:
        if is_chap_head(el) and re.match(r'^CHƯƠNG\s+6\.', S(el)):
            replace_in_para(el, r'CHƯƠNG\s+6\.', lambda mm: 'CHƯƠNG VI.')
            HITS['ch6'] += 1

    # ----- đưa mục 4.4 (tiền sản xuất) vào chương III (chiến thuật), đánh số lại -----
    def sidx(prefix):
        hits = [i for i, el in enumerate(chapters)
                if el.tag == W('p') and style(el) == 'Heading2' and S(el).strip().startswith(prefix)]
        if len(hits) != 1:
            raise SystemExit('mốc mục không rõ: %s (%d)' % (prefix, len(hits)))
        return hits[0]

    i44, i45, i35 = sidx('4.4 Tiền sản xuất'), sidx('4.5 Triển khai'), sidx('3.5 Tiến độ')
    assert i35 < i44 < i45, 'thứ tự mục không đúng'
    block = chapters[i44 + 1:i45]          # đoạn dẫn + 4.4.1–4.4.3 (bỏ tiêu đề 4.4)
    chapters = chapters[:i44] + chapters[i45:]
    # tiêu đề tiếng Anh mồ côi trong nguồn (không có nội dung đi kèm, trùng số 6.4.1)
    chapters = [el for el in chapters
                if not (el.tag == W('p') and S(el).startswith('6.4.1 For FPTU'))]
    chapters = chapters[:i35] + block + chapters[i35:]
    SUB_NEW = {'1': ('3.4.3', 'Hoạt động offline'),
               '2': ('3.4.4', 'Hoạt động online'),
               '3': ('3.4.5', 'Hoạt động truyền thông khác')}
    for el in block:
        if el.tag == W('p') and style(el) == 'Heading3':
            m = re.match(r'^[•\s]*4\.4\.([123])\s', S(el))
            if m:
                num, title = SUB_NEW[m.group(1)]
                replace_in_para(el, r'^.*$', lambda mm, n=num, t=title: '%s %s' % (n, t))
                HITS['sub44'] = HITS.get('sub44', 0) + 1

    def sec_new(old):
        """Số mục cũ -> số mục mới sau khi chuyển mục 4.4 và đánh số lại chương IV."""
        fixed = {'4.4.1': '3.4.3', '4.4.2': '3.4.4', '4.4.3': '3.4.5', '4.4': '3.4'}
        return fixed[old] if old in fixed else '4.4' + old[3:]   # 4.5(.x) -> 4.4(.x)

    SEC_REF = r'((?:mục|Mục)\s+)(4\.4\.[123]|4\.4|4\.5(?:\.\d+)*)(?!\d)'
    SEC_HEAD = r'^([•\s]*)(4\.5(?:\.\d+)*)(?=\s)'
    for el in chapters:
        for p_ in para_list(el):
            if re.search(SEC_REF, txt(p_)):
                replace_in_para(p_, SEC_REF, lambda mm: mm.group(1) + sec_new(mm.group(2)))
                HITS['secref'] = HITS.get('secref', 0) + 1
        if el.tag == W('p') and style(el) in ('Heading2', 'Heading3') and re.match(SEC_HEAD, txt(el)):
            replace_in_para(el, SEC_HEAD, lambda mm: mm.group(1) + sec_new(mm.group(2)))

    # ----- chú thích Bảng/Hình theo chương -----
    chap = 0
    counter = {}
    CAPS = []
    for el in chapters:
        chap = chapter_of(el, chap)
        if is_chap_head(el) or (el.tag == W('p') and style(el) == 'Heading1'):
            continue
        for p in para_list(el):
            m = CAP_RE.match(txt(p))
            if not m:
                continue
            kind, old = m.group(2), m.group(3)
            counter[(kind, chap)] = counter.get((kind, chap), 0) + 1
            new = '%d.%d' % (chap, counter[(kind, chap)])
            CAPS.append({'kind': kind, 'old': old, 'chap': chap, 'new': new, 'para': p})

    UNRES = []

    def resolve(kind, old, ctx):
        cands = [c for c in CAPS if c['kind'] == kind and c['old'] == old]
        if ctx:
            inside = [c for c in cands if c['chap'] == ctx]
            if inside:
                return inside[0]['new']
        if len(cands) == 1:
            return cands[0]['new']
        UNRES.append('%s %s (chương %s, %d ứng viên)' % (kind, old, ctx, len(cands)))
        return None

    cap_ids = set(id(c['para']) for c in CAPS)

    def ref_fn(ctx):
        def rep(m):
            kind = m.group(1)
            a = resolve(kind, m.group(2), ctx)
            if a is None:
                return m.group(0)
            s = '%s %s' % (kind, a)
            if m.group(4):
                b = resolve(kind, m.group(4), ctx)
                if b is None:
                    return m.group(0)
                s += m.group(3) + b
            return s
        return rep

    # tham chiếu trong thân (đổi trước khi đổi số chú thích)
    chap = 0
    for el in chapters:
        chap = chapter_of(el, chap)
        for p in para_list(el):
            if id(p) in cap_ids:
                continue
            replace_in_para(p, REF_RE.pattern, ref_fn(chap))
    for el in summary + loi + appendix:
        for p in para_list(el):
            if id(p) in cap_ids:
                continue
            replace_in_para(p, REF_RE.pattern, ref_fn(None))

    for c in CAPS:
        n = replace_in_para(c['para'], r'^(\s*)' + re.escape(c['kind']) + r'\s+' + re.escape(c['old']) + r'\.(?=\s|$)',
                            lambda m, k=c['kind'], nw=c['new']: '%s %s.' % (k, nw))
        if n != 1:
            raise SystemExit('không đổi được chú thích: %s %s' % (c['kind'], c['old']))

    # ----- danh sách mục (thứ tự tài liệu) -----
    HEADS = []  # (lvl, text)
    HEADS.append((1, 'APPROVAL SHEET'))
    for el in summary + loi:
        if el.tag == W('p') and style(el) in ('Heading1', 'Heading2'):
            HEADS.append((1 if style(el) == 'Heading1' else 2, S(el)))
    HEADS.append((1, 'DANH MỤC TỪ VIẾT TẮT'))
    for el in chapters:
        if is_chap_head(el):
            HEADS.append((1, S(el).replace('CHƯƠNG 6.', 'CHƯƠNG VI.')))
        elif el.tag == W('p') and (num_level(el) or style(el) in ('Heading1', 'Heading2')):
            lvl = num_level(el) or (1 if style(el) == 'Heading1' else 2)
            if lvl <= 2:
                HEADS.append((lvl, S(el)))
    HEADS.append((1, 'TÀI LIỆU THAM KHẢO'))
    for el in appendix:
        if el.tag == W('p') and style(el) in ('Heading1', 'Heading2'):
            HEADS.append((1 if style(el) == 'Heading1' else 2, S(el)))
        elif el.tag == W('p') and S(el) == 'PHỤ LỤC':
            HEADS.append((1, 'PHỤ LỤC'))
    # đảm bảo mục PHỤ LỤC có mặt
    if not any(h[1] == 'PHỤ LỤC' for h in HEADS):
        HEADS.append((1, 'PHỤ LỤC'))

    # ----- tài liệu tham khảo (bản nháp, từ trích dẫn trong thân) -----
    REFS = sorted([
        'Aguilar, F. J. (1967). [CẦN BỔ SUNG: tên tài liệu và nhà xuất bản].',
        'Arndt, R. (1967). [CẦN BỔ SUNG: tên tài liệu và nhà xuất bản]. [Cần xác nhận có trùng với Aguilar (1967).]',
        'Chiến lược phát triển thể dục, thể thao đến năm 2030. [CẦN BỔ SUNG: số quyết định và ngày ban hành].',
        'Chiến lược phát triển văn hóa đến năm 2030 (Quyết định số 1909/QĐ-TTg). [CẦN BỔ SUNG: ngày ban hành].',
        'China. (2021). [CẦN BỔ SUNG: tên tài liệu và nguồn]. [Trong thân bài có lúc ghi là Trung Quốc (2021), cần thống nhất.]',
        'Hùng Sư Thiếu Niên. (2021). [CẦN BỔ SUNG: tên bài viết, nguồn và đường dẫn].',
        'Liên đoàn Lân Sư Rồng Việt Nam. (2024). Luật thi đấu [CẦN BỔ SUNG: tên đầy đủ và số hiệu]. [Trong thân bài có các tên: Competition Rules, Rules of the Vietnam Lion and Dragon Dance Federation, Luật thi đấu của Liên đoàn.]',
        'Sở Văn hóa, Thể thao và Du lịch tỉnh Hưng Yên. (2024, 2025, 2026). [CẦN BỔ SUNG: tên tài liệu và đường dẫn].',
        'Sugiyama, M. S., & Andree, S. (2011). [CẦN BỔ SUNG: tên sách hoặc bài báo và nhà xuất bản].',
        'Tuoi Tre News. (2025). [CẦN BỔ SUNG: tiêu đề bài báo và đường dẫn].',
        'Zhang, Mahakhan, & Tongdecharoen. (2026). [CẦN BỔ SUNG: tiêu đề bài báo]. International Journal of Physical Activity and Health.',
    ], key=lambda x: x.lower())

    # ----- mục lục, danh mục -----
    def pg(key):
        return str(pages.get(key, '00'))

    toc = [mk_par('MỤC LỤC', 32, bold=True, jc='left', line=480, after=240, page_break=True)]
    for i, (lvl, text) in enumerate(HEADS):
        if lvl == 1:
            toc.append(mk_par('%s\t%s' % (text, pg('h%d' % i)), 24, bold=True, jc='left', line=240,
                              before=120, after=60, tabs=[('right', TEXT_W, 'dot')]))
        else:
            toc.append(mk_par('%s\t%s' % (text, pg('h%d' % i)), 24, jc='left', line=240, after=60,
                              tabs=[('right', TEXT_W, 'dot')], ind={'left': 360}))

    def list_block(title, kind):
        out = [mk_par(title, 32, bold=True, jc='left', line=480, after=240, page_break=True)]
        for ci, c in enumerate(CAPS):
            if c['kind'] != kind:
                continue
            label = '%s %s. %s' % (c['kind'], c['new'], txt(c['para']).strip()[len(c['kind']) + len(c['new']) + 3:].strip())
            out.append(mk_par('%s\t%s' % (label[:150], pg('c%d' % ci)), 24, jc='left', line=240, after=60,
                              tabs=[('right', TEXT_W, 'dot')]))
        return out

    lof = list_block('DANH MỤC HÌNH', 'Hình')
    lot = list_block('DANH MỤC BẢNG', 'Bảng')

    # ----- định dạng các đoạn có sẵn -----
    for el in summary + loi + chapters + appendix:
        if el.tag == W('p'):
            format_para(el)
        elif el.tag == W('tbl'):
            format_table(el)
    for el in appendix:
        if el.tag == W('p') and S(el) == 'PHỤ LỤC':
            set_ppr(el, 480, 'left', before=0, after=240, keep_next=True, page_break=True)
            runs_fmt(el, 32, bold=True)
    tva_format = mk_par(S(tva_head), 32, bold=True, jc='left', line=480, after=240, page_break=True)
    format_table(tva_tbl)
    refs = [mk_par('TÀI LIỆU THAM KHẢO', 32, bold=True, jc='left', line=480, after=240, page_break=True)]
    for r in REFS:
        refs.append(mk_par(r, 24, jc='left', line=480, ind={'left': 720, 'hanging': 720}))

    # ----- trang bìa -----
    cover = [
        mk_par('BỘ GIÁO DỤC VÀ ĐÀO TẠO', 26, bold=True, jc='center', line=240, after=60),
        mk_par('TRƯỜNG ĐẠI HỌC FPT', 26, bold=True, jc='center', line=240, after=360),
        mk_par('[Chèn logo theo mẫu Phụ lục A]', 20, italic=True, jc='center', line=240, after=480),
        mk_par('CAPSTONE PROJECT DOCUMENT', 28, bold=True, jc='center', line=240, after=240),
        mk_par(title, 32, bold=True, jc='center', line=240, after=480),
        mk_par('Mã nhóm (Group Code): GRA497_G23', 24, jc='center', line=240, after=240),
        mk_par('Thành viên nhóm (Group Members):', 24, bold=True, jc='center', line=240, after=120),
    ]
    for m_ in members:
        cover.append(mk_par(m_, 24, jc='center', line=240, after=60))
    cover.append(mk_par(supervisors[0], 24, jc='center', line=240, before=240, after=240))
    cover.append(mk_par('Project Code: [CẦN XÁC NHẬN DỮ LIỆU]', 24, jc='center', line=240, after=240))
    cover.append(mk_par('FALL 2026 – FPTU HANOI', 24, bold=True, jc='center', line=240, after=0))
    sec1 = OxmlElement('w:p')
    ppr = OxmlElement('w:pPr')
    s1 = copy.deepcopy(SECT)
    for f in s1.findall(W('footerReference')) + s1.findall(W('headerReference')):
        s1.remove(f)
    typ = s1.find(W('type'))
    if typ is None:
        typ = OxmlElement('w:type')
        s1.insert(0, typ)
    typ.set(W('val'), 'nextPage')
    ppr.append(s1)
    sec1.append(ppr)
    cover.append(sec1)

    approval = [
        mk_par('APPROVAL SHEET', 32, bold=True, jc='left', line=480, after=240),
        mk_par('[Chèn giấy xác nhận của doanh nghiệp có dấu đỏ. Dự án độc lập có thể bỏ, hoặc kèm xác nhận hợp tác của các tổ chức liên quan.]', 24, italic=True, jc='both', line=480),
    ]

    # ----- ghép lại -----
    for el in list(body):
        if el is not SECT:
            body.remove(el)
    seq = (cover + approval + summary + loi + toc + lof + lot + [tva_format, tva_tbl]
           + chapters + refs + appendix)
    for el in seq:
        SECT.addprevious(el)

    for old in SECT.findall(W('pgNumType')):
        SECT.remove(old)
    pgn = OxmlElement('w:pgNumType')
    pgn.set(W('start'), '1')
    anchor = SECT.find(W('cols')) if SECT.find(W('cols')) is not None else SECT.find(W('docGrid'))
    if anchor is not None:
        anchor.addprevious(pgn)
    else:
        SECT.append(pgn)
    for pgmar in SECT.findall(W('pgMar')):
        for k_, v in (('top', 1440), ('bottom', 1440), ('left', 1440), ('right', 1440), ('header', 720), ('footer', 720), ('gutter', 0)):
            pgmar.set(W(k_), str(v))
    sec_body = d.sections[-1]
    sec_body.footer.is_linked_to_previous = False
    fp = sec_body.footer.paragraphs[0]
    for r in list(fp._p):
        if r.tag != W('pPr'):
            fp._p.remove(r)

    def fld(p, instr, shown):
        for kind_, extra in (('begin', None), ('instr', instr), ('separate', None), ('text', shown), ('end', None)):
            r = OxmlElement('w:r')
            rpr = OxmlElement('w:rPr')
            r.append(rpr)
            set_font(rpr, 24)
            if kind_ == 'instr':
                it = OxmlElement('w:instrText')
                it.set(XS, 'preserve')
                it.text = extra
                r.append(it)
            elif kind_ == 'text':
                t = OxmlElement('w:t')
                t.text = extra
                r.append(t)
            else:
                fc = OxmlElement('w:fldChar')
                fc.set(W('fldCharType'), kind_)
                r.append(fc)
            p._p.append(r)
    fld(fp, ' PAGE ', '1')
    set_ppr(fp._p, 240, 'center')
    d.save(out)

    meta = {
        'heads': [{'key': 'h%d' % i, 'lvl': lvl, 'text': text} for i, (lvl, text) in enumerate(HEADS)],
        'caps': [{'key': 'c%d' % i, 'kind': c['kind'], 'old': c['old'], 'new': c['new'],
                  'text': txt(c['para']).strip()} for i, c in enumerate(CAPS)],
        'unres': UNRES,
        'hits': HITS,
    }
    json.dump(meta, open(meta_out, 'w'), ensure_ascii=False, indent=1)
    print('đoạn tiếng Anh đã bỏ (chương):', DROPPED[0])
    print('chú thích:', len(CAPS), '| mục:', len(HEADS), '| chưa giải được:', len(UNRES), HITS)
    for u in UNRES[:30]:
        print('  UNRES', u)


# ---------- định vị trang trong PDF ----------
def locate(pdf, meta_path, pages_out):
    meta = json.load(open(meta_path))
    raw = subprocess.run(['pdftotext', pdf, '-'], capture_output=True, text=True).stdout
    pages = raw.split('\f')
    npages = [norm(p) for p in pages]
    dots = re.compile(r'\.{6,}|…{2,}')
    is_toc = [bool(dots.search(p)) for p in pages]
    ap = next(i for i, p in enumerate(npages) if norm('APPROVAL SHEET') in p and not is_toc[i])
    result, missing = {}, []
    cur = ap
    for h in meta['heads']:
        key = norm(h['text'])[:40]
        found = None
        for i in range(cur, len(pages)):
            if is_toc[i]:
                continue
            if key and key in npages[i]:
                found = i
                break
        if found is None:
            missing.append(h['text'])
            continue
        result[h['key']] = found - ap + 1
        cur = found
    cur = ap
    for c in meta['caps']:
        key = norm(c['text'])[:45]
        found = None
        for i in range(cur, len(pages)):
            if is_toc[i]:
                continue
            if key and key in npages[i]:
                found = i
                break
        if found is None:
            missing.append(c['new'] + ' ' + c['text'][:40])
            continue
        result[c['key']] = found - ap + 1
        cur = found
    json.dump(result, open(pages_out, 'w'), ensure_ascii=False, indent=1)
    print('định vị:', len(result), '| không tìm thấy:', len(missing))
    for m in missing[:30]:
        print('  MISSING', m)


if __name__ == '__main__':
    if sys.argv[1] == 'locate':
        locate(sys.argv[2], sys.argv[3], sys.argv[4])
    else:
        src, out, meta_out = sys.argv[2:5]
        pages_arg = json.load(open(sys.argv[5])) if len(sys.argv) > 5 else {}
        pdf_txt = os.environ.get('PDF_TXT') or None
        build(src, out, meta_out, pages_arg, pdf_txt)
