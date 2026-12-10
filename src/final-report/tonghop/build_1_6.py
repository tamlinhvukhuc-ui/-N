"""Gom Chương I–VI (thẻ Tiếng Việt) của FINAL REPORT thành một file .docx, đánh số lại Bảng/Hình
theo chương (Bảng X.Y, Hình X.Y), dàn lại định dạng theo quy định GRA497 và xuất bảng ánh xạ số cũ -> mới.

Chỉ sửa những gì quy tắc dự án yêu cầu bắt buộc:
  - ghi đủ tên giải (tengiai.py);
  - đổi câu nhạy cảm về Liên đoàn và cụm từ bị cấm;
  - nhãn tiếng Anh trong thân bài tiếng Việt (theo danh sách đã dùng ở build4).
Mọi lỗi nội dung khác chỉ được ghi vào note, không sửa.

Dùng: python3 -I build_1_6.py fr.docx out.docx [thư_mục_src/final-report] [bảng_ánh_xạ.json]
"""
import sys, re, copy, json
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, Emu

src, out = sys.argv[1:3]
tgdir = sys.argv[3] if len(sys.argv) > 3 else '/home/user/-N/src/final-report'
mapout = sys.argv[4] if len(sys.argv) > 4 else None
sys.path.insert(0, tgdir)
import tengiai

d = docx.Document(src)
body = d.element.body
E = list(body.iterchildren())
W = lambda t: qn('w:' + t)
XS = '{http://www.w3.org/XML/1998/namespace}space'
FONT = 'Times New Roman'
ROMAN = {'I': 1, 'II': 2, 'III': 3, 'IV': 4, 'V': 5, 'VI': 6}


def txt(el):
    return ''.join(x.text or '' for x in el.iter(W('t')))


def style(p):
    ppr = p.find(W('pPr'))
    if ppr is None or ppr.find(W('pStyle')) is None:
        return ''
    return ppr.find(W('pStyle')).get(W('val'))


# ---------- 1. vùng cần lấy ----------
C1 = next(i for i, e in enumerate(E) if e.tag == W('p') and txt(e).strip().startswith('CHƯƠNG I. GIỚI THIỆU') and i > 3100)
REF_END = next(i for i, e in enumerate(E) if e.tag == W('p') and txt(e).strip().startswith('TÀI LIỆU THAM KHẢO') and i > C1)
COVER = [E[i] for i in range(3, 13)]          # tên dự án, mã nhóm, thành viên, GVHD, học kỳ
assert txt(E[3]).startswith('Tam Linh Vũ Khúc') and txt(E[12]).strip().startswith('FALL 2026'), 'trang bìa đổi'
VN = [E[i] for i in range(C1, REF_END)]

# ---------- 2. đánh số lại (theo chương) ----------
cap_re = re.compile(r'^(\s*)(Bảng|Hình)\s+(\d+)\.')
chap = 0
counter = {}
MAP = {}          # (loại, số cũ) -> nhãn mới 'X.Y'
CAPS = []         # (loại, nhãn mới, nhãn cũ, text)
for el in VN:
    if el.tag == W('p') and style(el) == 'Heading1':
        m = re.match(r'CHƯƠNG ([IVX]+)\.', txt(el).strip())
        chap = ROMAN[m.group(1)]
        continue
    for p in ([el] if el.tag == W('p') else list(el.iter(W('p')))):
        m = cap_re.match(txt(p))
        if m:
            kind, old = m.group(2), int(m.group(3))
            key = (kind, chap)
            counter[key] = counter.get(key, 0) + 1
            new = '%d.%d' % (chap, counter[key])
            assert (kind, old) not in MAP, ('trùng số cũ', kind, old)
            MAP[(kind, old)] = new
            CAPS.append((kind, new, '%s %d' % (kind, old), txt(p).strip()[:90]))

REF = re.compile(r'\b(Bảng|Hình)\s+(\d+)(?:(\s*[–-]\s*)(\d+))?\b')
UNRES = []


def remap_text(s):
    def rep(m):
        kind = m.group(1)
        a = int(m.group(2))
        if (kind, a) not in MAP:
            UNRES.append(m.group(0)); return m.group(0)
        out_ = '%s %s' % (kind, MAP[(kind, a)])
        if m.group(4):
            b = int(m.group(4))
            if (kind, b) not in MAP:
                UNRES.append(m.group(0)); return m.group(0)
            out_ += m.group(3) + MAP[(kind, b)]
        return out_
    return REF.sub(rep, s)


# ---------- 3. chữ: tên giải, nhãn tiếng Anh, câu nhạy cảm, cụm bị cấm ----------
PROT = re.compile(r'(?:(?:[Gg]iải|GIẢI)(?: đấu)? )?["“]?Thiên Linh Tranh Vũ["”]?\s*(?:[|–-]\s*)?Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng [Ll]ần thứ I [Nn]ăm 2026')
PROTU = re.compile(r'(?:GIẢI )?["“]?THIÊN LINH TRANH VŨ["”]?\s*(?:[|–-]\s*)?GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026')
FULLC = '“Thiên Linh Tranh Vũ” Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
FULLU = '“THIÊN LINH TRANH VŨ” GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026'


def name(s):
    s = PROT.sub('\x02', s); s = PROTU.sub('\x03', s)
    s = tengiai.apply(s)
    s = s.replace(tengiai.FULL, FULLC).replace(tengiai.FULL_UP, FULLU)
    return s.replace('\x02', FULLC).replace('\x03', FULLU)


LABELS = [('Implementation', 'Triển khai'), ('Participants', 'Thành phần tham dự'),
          ('Representatives of Stakeholders:', 'Đại diện các bên liên quan:'), ('Invited Guests:', 'Khách mời:'),
          ('Offline Communication Activities', 'Hoạt động truyền thông offline'),
          ('Online Communication Activities', 'Hoạt động truyền thông online')]
SENS = [
    ('Tuy nhiên, Liên đoàn đang trong giai đoạn có biến động nội bộ nên chưa thể đứng ra bảo trợ với tư cách đơn vị. Bên cạnh đó, quan hệ giữa một số bên liên quan nằm ngoài phạm vi dự án cũng khiến việc kết nối với giới chuyên môn gặp thêm trở ngại.',
     'Tuy nhiên, tại thời điểm triển khai, Liên đoàn chưa thể đứng ra bảo trợ với tư cách đơn vị.'),
    ('Biến động từ các bên liên quan: Liên đoàn Lân Sư Rồng, vốn được kỳ vọng là đơn vị bảo trợ chuyên môn, gặp bất ổn trong nội bộ.',
     'Thay đổi từ các bên liên quan: Liên đoàn Lân Sư Rồng, vốn được kỳ vọng là đơn vị bảo trợ chuyên môn, chưa thể đứng ra bảo trợ với tư cách đơn vị.'),
    ('góp phần xóa bỏ định kiến về bộ môn', 'mang đến cho công chúng một góc nhìn mới về bộ môn'),
]
hits = {'name': 0, 'label': 0, 'sens': 0}


def fix_text(el):
    """áp các thay đổi chữ cho từng w:t (không nối các run)"""
    for t in el.iter(W('t')):
        if not t.text:
            continue
        s = t.text
        n = s
        if 'Tranh Vũ' in n or 'TRANH VŨ' in n:
            n = name(n)
            if n != s: hits['name'] += 1
        for o, nw in LABELS:
            if o in n and (n.strip() == o or o.endswith(':') or 'Communication' in o):
                n = n.replace(o, nw); hits['label'] += 1
        for o, nw in SENS:
            if o in n:
                n = n.replace(o, nw); hits['sens'] += 1
        if n != s:
            t.text = n


for el in VN:
    fix_text(el)
    if el.tag == W('p'):
        pass
# nhãn "Online Communication Activities Dự án" (nối với tên dự án) và các cụm dính trong cùng đoạn
for el in VN:
    for t in el.iter(W('t')):
        if t.text and 'Online Communication Activities Dự án' in t.text:
            t.text = t.text.replace('Online Communication Activities Dự án', 'Hoạt động truyền thông online: Dự án')

# ---------- 4. số Bảng/Hình và tham chiếu ----------
for el in VN:
    paras = [el] if el.tag == W('p') else list(el.iter(W('p')))
    for p in paras:
        m = cap_re.match(txt(p))
        if m:
            kind, old = m.group(2), int(m.group(3))
            new = MAP[(kind, old)]
            done = False
            for t in p.iter(W('t')):
                if t.text and re.search(r'%s\s+%d\.' % (kind, old), t.text):
                    t.text = re.sub(r'%s\s+%d\.' % (kind, old), '%s %s.' % (kind, new), t.text, count=1)
                    done = True
                    break
            if not done:
                raise SystemExit('không sửa được số chú thích: ' + txt(p)[:60])
            # phần còn lại của chú thích vẫn có thể chứa tham chiếu
            for t in p.iter(W('t')):
                if t.text and t is not None:
                    pass
            p.set('capdone', '1')
for el in VN:
    paras = [el] if el.tag == W('p') else list(el.iter(W('p')))
    for p in paras:
        for t in p.iter(W('t')):
            if t.text and REF.search(t.text):
                if p.get('capdone'):
                    # chỉ đổi phần sau số chú thích
                    head = re.match(r'^(\s*(?:Bảng|Hình)\s+\d+\.\d+\.)', t.text)
                    if head:
                        rest = t.text[head.end():]
                        t.text = head.group(1) + remap_text(rest)
                        continue
                t.text = remap_text(t.text)
for el in VN:
    for p in ([el] if el.tag == W('p') else el.iter(W('p'))):
        if p.get('capdone'):
            del p.attrib['capdone']
if UNRES:
    raise SystemExit('tham chiếu không có chú thích: %s' % sorted(set(UNRES)))

# ---------- 5. định dạng ----------
TNR_RPR = None


def set_font(rpr, size_half_pts, bold=None, italic=None, color=None):
    rf = rpr.find(W('rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.insert(0, rf)
    for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        rf.set(W(a), FONT)
    for tag in ('sz', 'szCs'):
        e = rpr.find(W(tag))
        if e is None:
            e = OxmlElement('w:' + tag); rpr.append(e)
        e.set(W('val'), str(size_half_pts))
    if bold is not None:
        for tag in ('b', 'bCs'):
            e = rpr.find(W(tag))
            if bold:
                if e is None:
                    e = OxmlElement('w:' + tag); rf.addnext(e)
            elif e is not None:
                rpr.remove(e)
    if italic is not None:
        e = rpr.find(W('i'))
        if italic and e is None:
            e = OxmlElement('w:i'); rf.addnext(e)
        elif not italic and e is not None:
            rpr.remove(e)
    if color:
        e = rpr.find(W('color'))
        if e is None:
            e = OxmlElement('w:color'); rpr.append(e)
        e.set(W('val'), color)


def set_ppr(p, line, jc, before=0, after=0, keep_next=False, page_break=False, left=None):
    ppr = p.find(W('pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr'); p.insert(0, ppr)
    for tag in ('spacing', 'jc', 'keepNext', 'pageBreakBefore', 'widowControl'):
        for e in ppr.findall(W(tag)):
            ppr.remove(e)
    sp = OxmlElement('w:spacing')
    sp.set(W('before'), str(before)); sp.set(W('after'), str(after))
    sp.set(W('line'), str(line)); sp.set(W('lineRule'), 'auto')
    ppr.append(sp)
    if keep_next:
        ppr.insert(0, OxmlElement('w:keepNext'))
    if page_break:
        pb = OxmlElement('w:pageBreakBefore'); ppr.insert(0, pb)
    jc_e = OxmlElement('w:jc'); jc_e.set(W('val'), jc); ppr.append(jc_e)
    # thứ tự phần tử pPr theo schema: keepNext, pageBreakBefore, ..., spacing, ind, jc, rPr
    order = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'numPr', 'pBdr', 'shd', 'tabs',
             'spacing', 'ind', 'contextualSpacing', 'jc', 'rPr', 'sectPr']
    kids = list(ppr)
    kids.sort(key=lambda x: order.index(x.tag.split('}')[1]) if x.tag.split('}')[1] in order else 50)
    for k in kids:
        ppr.remove(k)
    for k in kids:
        ppr.append(k)


def runs_fmt(p, size, bold=None, italic=None, color=None):
    for r in p.iter(W('r')):
        rpr = r.find(W('rPr'))
        if rpr is None:
            rpr = OxmlElement('w:rPr'); r.insert(0, rpr)
        set_font(rpr, size, bold=bold, italic=italic, color=color)
    # đoạn trống vẫn cần cỡ chữ để không lệch dòng
    ppr = p.find(W('pPr'))
    if ppr is not None:
        rp = ppr.find(W('rPr'))
        if rp is None:
            rp = OxmlElement('w:rPr'); ppr.append(rp)
        set_font(rp, size)


BULLET = re.compile(r'^\s*[•–◦○]')


def classify(p):
    s = style(p)
    t = txt(p)
    if s == 'Heading1': return 'H1'
    if s == 'Heading2': return 'H2'
    if s == 'Heading3': return 'H3'
    if s == 'Heading4': return 'H4'
    if cap_re.match(t) or re.match(r'^\s*(Bảng|Hình)\s+\d+\.\d+\.', t): return 'CAP'
    if p.find('.//' + W('drawing')) is not None or p.find('.//' + W('pict')) is not None:
        return 'IMG'
    return 'BODY'


def format_body_para(p):
    k = classify(p)
    if k == 'H1':
        set_ppr(p, 480, 'left', before=0, after=240, keep_next=True, page_break=True)
        runs_fmt(p, 32, bold=True, italic=False, color='000000')
    elif k == 'H2':
        set_ppr(p, 480, 'left', before=0, after=0, keep_next=True)
        runs_fmt(p, 28, bold=True, italic=False, color='000000')
    elif k == 'H3':
        set_ppr(p, 480, 'left', before=0, after=0, keep_next=True)
        runs_fmt(p, 26, bold=True, italic=False, color='000000')
    elif k == 'H4':
        set_ppr(p, 480, 'left', before=0, after=0, keep_next=True)
        runs_fmt(p, 24, bold=True, italic=False, color='000000')
    elif k == 'CAP':
        set_ppr(p, 480, 'center', before=0, after=0, keep_next=False)
        runs_fmt(p, 24, italic=True, color='000000')
    elif k == 'IMG':
        set_ppr(p, 240, 'center', before=120, after=120, keep_next=True)
        runs_fmt(p, 24)
    else:
        set_ppr(p, 480, 'both', before=0, after=0)
        runs_fmt(p, 24)


def format_cell_para(p):
    set_ppr(p, 240, 'left', before=0, after=0)
    runs_fmt(p, 22)


# đoạn thân bài & đề mục
for el in VN:
    if el.tag == W('p'):
        format_body_para(el)
    elif el.tag == W('tbl'):
        for p in el.iter(W('p')):
            format_cell_para(p)
        # căn bảng trong lề
        tblpr = el.find(W('tblPr'))
        if tblpr is not None and tblpr.find(W('jc')) is None:
            jc = OxmlElement('w:jc'); jc.set(W('val'), 'center')
            tblpr.append(jc)

# ---------- 6. trang bìa, ngắt mục, số trang ----------
# lấy lại các đoạn bìa, căn giữa, bỏ hình chip và khoảng trắng
cover_out = []
def cover_par(text, size, bold=False, italic=False, before=0, after=240):
    p = OxmlElement('w:p')
    ppr = OxmlElement('w:pPr'); p.append(ppr)
    r = OxmlElement('w:r'); rpr = OxmlElement('w:rPr'); r.append(rpr)
    t = OxmlElement('w:t'); t.set(XS, 'preserve'); t.text = text; r.append(t); p.append(r)
    set_ppr(p, 480, 'center', before=before, after=after)
    runs_fmt(p, size, bold=bold, italic=italic, color='000000')
    return p

cover_out.append(cover_par('BẢN NHÁP TỔNG HỢP CHƯƠNG I–VI', 24, bold=True, before=0, after=120))
cover_out.append(cover_par('(chưa duyệt; chờ trang trình bày lại theo Phụ lục A)', 22, italic=True, after=480))
for el in COVER:
    if el.tag != W('p'):
        continue
    if not txt(el).strip():
        continue
    cp = copy.deepcopy(el)
    for b in list(cp.iter(W('bookmarkStart'))) + list(cp.iter(W('bookmarkEnd'))):
        b.getparent().remove(b)
    is_title = txt(el).startswith('Tam Linh Vũ Khúc')
    set_ppr(cp, 480, 'center', before=0, after=240)
    runs_fmt(cp, 32 if is_title else 24, bold=(is_title or txt(el).startswith('CAPSTONE')), italic=False, color='000000')
    cover_out.append(cp)
cover_out.append(cover_par('[CẦN ĐỐI CHIẾU với mẫu trang bìa Phụ lục A của GRA497 (mã sinh viên, học kỳ, tên đề tài tiếng Việt)]',
                           20, italic=True, before=480, after=0))

# xóa thân cũ
sect = body.find(W('sectPr'))
for el in list(body.iterchildren()):
    if el is not sect:
        body.remove(el)

# section 1 = trang bìa (không số trang): đoạn mang sectPr
sec1 = OxmlElement('w:p')
ppr = OxmlElement('w:pPr')
s1 = copy.deepcopy(sect)
for f in s1.findall(W('footerReference')) + s1.findall(W('headerReference')):
    s1.remove(f)
typ = s1.find(W('type'))
if typ is None:
    typ = OxmlElement('w:type'); s1.insert(0, typ)
typ.set(W('val'), 'nextPage')
ppr.append(s1)
sec1.append(ppr)

for el in cover_out:
    sect.addprevious(el)
sect.addprevious(sec1)
for el in VN:
    sect.addprevious(el)

# lề 1 inch, khổ A4 giữ nguyên
def page_setup(s):
    pgmar = s.find(W('pgMar'))
    if pgmar is None:
        pgmar = OxmlElement('w:pgMar'); s.append(pgmar)
    for k, v in (('top', 1440), ('bottom', 1440), ('left', 1440), ('right', 1440), ('header', 720), ('footer', 720), ('gutter', 0)):
        pgmar.set(W(k), str(v))
page_setup(sect); page_setup(s1)

# section 2 (thân bài): số trang căn giữa cuối trang, bắt đầu từ 1
for old in sect.findall(W('pgNumType')):
    sect.remove(old)
pg = OxmlElement('w:pgNumType'); pg.set(W('start'), '1')
anchor_el = sect.find(W('cols')) if sect.find(W('cols')) is not None else sect.find(W('docGrid'))
if anchor_el is not None:
    anchor_el.addprevious(pg)
else:
    sect.append(pg)
# python-docx: đặt footer cho section cuối
sec_body = d.sections[-1]
sec_body.footer.is_linked_to_previous = False
fp = sec_body.footer.paragraphs[0]
for r in list(fp._p):
    if r.tag != W('pPr'):
        fp._p.remove(r)
def fld(p, instr):
    for kind, extra in (('begin', None), ('instr', instr), ('separate', None), ('text', '1'), ('end', None)):
        r = OxmlElement('w:r')
        rpr = OxmlElement('w:rPr'); r.append(rpr)
        set_font(rpr, 24)
        if kind == 'instr':
            it = OxmlElement('w:instrText'); it.set(XS, 'preserve'); it.text = extra; r.append(it)
        elif kind == 'text':
            t = OxmlElement('w:t'); t.text = extra; r.append(t)
        else:
            fc = OxmlElement('w:fldChar'); fc.set(W('fldCharType'), kind); r.append(fc)
        p._p.append(r)
fld(fp, ' PAGE ')
set_ppr(fp._p, 240, 'center')
# trang bìa: không footer (section 1 không có footerReference)
sec_cover = d.sections[0]

d.save(out)
if mapout:
    json.dump({'map': {'%s %d' % k: v for k, v in MAP.items()}, 'caps': CAPS}, open(mapout, 'w'), ensure_ascii=False, indent=1)
print('chương:', len(set(c[1].split('.')[0] for c in CAPS)), 'bảng/hình:', len(CAPS))
print('đổi số:', {k: v for k, v in list(MAP.items())[:0]})
print('đã áp dụng:', hits)
