"""Dàn lại Chương III theo outline Chương III của bản mẫu (Hương Truyền Khói Nối).
Phần nào bản mẫu trình bày bằng bảng thì ở đây cũng là bảng; hộp chuỗi nội dung của mẫu
được làm thành bảng một ô.
Nguồn: bản export docx của Google Doc FINAL REPORT, thẻ TỔNG (TIẾNG VIỆT), ngày 10/12/2026.
Mục 3.1 lấy dữ liệu từ build31.py.
Dùng: python3 -I build3.py fr.docx out.docx <thư mục chứa tengiai.py> <đường dẫn build31.py>"""
import sys, re, copy
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

src, out, tgdir, b31 = sys.argv[1:5]
sys.path.insert(0, tgdir)
import tengiai

# dữ liệu mục 3.1 (bảng giai đoạn) lấy từ build31.py, chỉ phần khai báo hằng số
_code = open(b31, encoding='utf-8').read().split("RED, GOLD_LIGHT")[0]
_code = _code.split('import sys', 1)[0] + _code.split('from docx.oxml.ns import qn', 1)[1]
S31 = {}
exec(_code, S31)

d = docx.Document(src)
body = d.element.body
E = list(body.iterchildren())
W = lambda t: qn('w:' + t)


def txt(el):
    return ''.join(x.text or '' for x in el.iter(W('t')))


def find_par(start, end, prefix):
    for i in range(start, end):
        if E[i].tag == W('p') and txt(E[i]).strip().startswith(prefix):
            return i
    raise SystemExit('Không thấy: ' + prefix)


c3 = find_par(3600, len(E), 'CHƯƠNG III. PHÁT TRIỂN')
c4 = find_par(c3, len(E), 'CHƯƠNG IV. SẢN XUẤT')
assert (c3, c4) == (3666, 4059), (c3, c4)


def at(i, prefix, tag='p'):
    """kiểm tra phần tử nguồn đúng là cái cần lấy"""
    el = E[i]
    assert el.tag == W(tag), (i, el.tag)
    if prefix is not None:
        assert txt(el).strip().startswith(prefix), (i, txt(el)[:60])
    return i


TPL = {'H1': E[3666], 'H2': E[3668], 'H3': E[3723], 'P': E[3669], 'B': E[3725], 'CAP': E[3747]}
FULLW = 15.9  # bề rộng vùng chữ (cm)
RED, GOLD, CREAM = '711717', 'F6EBD0', 'FFF8EC'


def strip_marks(el):
    for tag in ('bookmarkStart', 'bookmarkEnd'):
        for b in list(el.iter(W(tag))):
            b.getparent().remove(b)
    return el


def C(i):
    return strip_marks(copy.deepcopy(E[i]))


def _rpr(r):
    rpr = r.find(W('rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr'); r.insert(0, rpr)
    return rpr


def _flag(r, *tags):
    rpr = _rpr(r)
    for t in tags:
        if rpr.find(W(t)) is None:
            x = OxmlElement('w:' + t); x.set(W('val'), 'single' if t == 'u' else '1')
            rpr.append(x)


def _clean(el):
    runs = el.findall(W('r'))
    for r in runs[1:]:
        el.remove(r)
    for h in el.findall(W('hyperlink')):
        el.remove(h)
    r0 = runs[0]
    for x in list(r0):
        if x.tag not in (W('rPr'), W('t')):
            r0.remove(x)
    if r0.find(W('t')) is None:
        t = OxmlElement('w:t'); r0.append(t)
    return r0


def _set(r, text):
    t = r.find(W('t')); t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')


def mk(kind, text):
    el = strip_marks(copy.deepcopy(TPL[kind]))
    _set(_clean(el), text)
    return el


def B(text, lead=None):
    """gạch đầu dòng, có thể có phần đầu in đậm"""
    el = strip_marks(copy.deepcopy(TPL['B']))
    r0 = _clean(el)
    _set(r0, '•           ')
    if lead:
        rb = copy.deepcopy(r0); _flag(rb, 'b', 'bCs'); _set(rb, lead); el.append(rb)
    if text:
        rn = copy.deepcopy(r0); _set(rn, (' ' if lead else '') + text); el.append(rn)
    return el if text else keep(el)


def LBL(text, underline=True, rest=None):
    """nhãn in đậm (gạch chân) thay cho đề mục cấp 4"""
    el = strip_marks(copy.deepcopy(TPL['P']))
    r0 = _clean(el)
    _flag(r0, 'b', 'bCs', *(('u',) if underline else ()))
    _set(r0, text)
    if rest:
        rn = copy.deepcopy(r0)
        rpr = rn.find(W('rPr'))
        for t in ('b', 'bCs', 'u'):
            x = rpr.find(W(t))
            if x is not None:
                rpr.remove(x)
        _set(rn, ' ' + rest); el.append(rn)
    return keep(el)


def keep(el):
    ppr = el.find(W('pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr'); el.insert(0, ppr)
    if ppr.find(W('keepNext')) is None:
        k = OxmlElement('w:keepNext')
        st = ppr.find(W('pStyle'))
        (st.addnext(k) if st is not None else ppr.insert(0, k))
    return el


def P(text):
    return mk('P', text)


def from_par(i, prefix=None, drop_lead=None, replace=None):
    """đoạn văn lấy từ nguồn, bỏ dấu đầu dòng/nhãn ở đầu nếu cần"""
    at(i, prefix)
    t = txt(E[i]).strip()
    t = re.sub(r'^•\s+', '', t)
    if drop_lead:
        assert t.startswith(drop_lead), (i, t[:60])
        t = t[len(drop_lead):].strip()
    for o, n in (replace or []):
        assert o in t, (i, o)
        t = t.replace(o, n)
    return P(t)


def bullet_from(i, prefix=None, lead=None):
    at(i, prefix)
    t = re.sub(r'^•\s+', '', txt(E[i]).strip())
    if lead:
        assert t.startswith(lead), (i, t[:60])
        return B(t[len(lead):].strip().lstrip(':').strip(), lead + ':')
    return B(t)


# ---------------- chú thích và đánh số bảng ----------------
CAPS = {}      # id(caption el) -> key
OLD = {}       # số bảng cũ -> key
KEYS = []


def cap(key, text, old=None):
    el = mk('CAP', 'Bảng ⟦%s⟧. %s' % (key, text))
    CAPS[id(el)] = key
    assert key not in KEYS, key
    KEYS.append(key)
    if old is not None:
        assert old not in OLD
        OLD[old] = key
    return el


def oldcap(i):
    """chú thích gốc -> (số cũ, phần chữ)"""
    m = re.match(r'^\s*Bảng\s+(\d+)\.\s*(.*)$', txt(E[i]))
    assert m, (i, txt(E[i])[:60])
    return int(m.group(1)), m.group(2).strip()


def T(ti, ci, key, title=None):
    """bảng gốc (chép nguyên) + chú thích đặt dưới bảng"""
    at(ti, None, 'tbl')
    n, t = oldcap(ci)
    return [C(ti), cap(key, title or t, old=n)]


def ref(key):
    return 'Bảng ⟦%s⟧' % key


# ---------------- bảng mới ----------------
def fmt_run(r, size=11, bold=False, italic=False, color=None):
    r.font.name = 'Times New Roman'
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), 'Times New Roman')
    r.font.size = Pt(size); r.bold = bold; r.italic = italic
    if color:
        r.font.color.rgb = RGBColor.from_string(color)


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    for s in tcPr.findall(W('shd')):
        tcPr.remove(s)
    sh = OxmlElement('w:shd'); sh.set(W('val'), 'clear'); sh.set(W('color'), 'auto'); sh.set(W('fill'), fill)
    tcPr.append(sh)


def borders(tbl, color='000000', sz=4):
    tblPr = tbl._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + side)
        e.set(W('val'), 'single'); e.set(W('sz'), str(sz)); e.set(W('space'), '0'); e.set(W('color'), color)
        b.append(e)
    tblPr.append(b)


def fill_cell(c, text, bold=False, color=None, align='left', size=11):
    """text: chuỗi; xuống dòng = đoạn mới; '**x**' ở đầu dòng = in đậm phần đó"""
    lines = text.split('\n') if text else ['']
    p = c.paragraphs[0]
    for k, line in enumerate(lines):
        if k:
            p = c.add_paragraph()
        p.alignment = {'left': WD_ALIGN_PARAGRAPH.LEFT, 'center': WD_ALIGN_PARAGRAPH.CENTER,
                       'just': WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
        pf = p.paragraph_format; pf.space_after = Pt(2); pf.space_before = Pt(0); pf.line_spacing = 1.15
        m = re.match(r'^\*\*(.+?)\*\*(.*)$', line)
        if m:
            fmt_run(p.add_run(m.group(1)), size, True, color=color)
            if m.group(2):
                fmt_run(p.add_run(m.group(2)), size, bold, color=color)
        else:
            fmt_run(p.add_run(line), size, bold, color=color)


def fix_layout(tb, widths):
    tb.autofit = False
    tblPr = tb._tbl.tblPr
    lay = OxmlElement('w:tblLayout'); lay.set(W('type'), 'fixed'); tblPr.append(lay)
    tw = tblPr.find(W('tblW'))
    if tw is None:
        tw = OxmlElement('w:tblW'); tblPr.append(tw)
    tw.set(W('type'), 'dxa'); tw.set(W('w'), str(int(sum(widths) * 567)))
    for gc, w in zip(tb._tbl.tblGrid.findall(W('gridCol')), widths):
        gc.set(W('w'), str(int(w * 567)))
    for row in tb.rows:
        for j, c in enumerate(row.cells):
            if j < len(widths):
                c.width = Cm(widths[j])
        trp = row._tr.get_or_add_trPr()
        cs = OxmlElement('w:cantSplit'); cs.set(W('val'), 'true'); trp.append(cs)


def table(header, rows, widths, label_cols=1, merge_cols=(), center_cols=(), size=11):
    """header: tiêu đề cột; rows: list hàng; None trong ô = gộp với ô phía trên (chỉ ở merge_cols)"""
    assert abs(sum(widths) - FULLW) < 0.05, sum(widths)
    tb = d.add_table(rows=1 + len(rows), cols=len(header))
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    borders(tb)
    for j, h in enumerate(header):
        c = tb.rows[0].cells[j]; shade(c, RED)
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        fill_cell(c, h, True, 'FFFFFF', 'center', size)
    for i, row in enumerate(rows, start=1):
        assert len(row) == len(header), row
        for j, v in enumerate(row):
            c = tb.rows[i].cells[j]
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if v is None:
                continue
            if j < label_cols:
                shade(c, GOLD)
            fill_cell(c, v, j < label_cols, None, 'center' if (j < label_cols or j in center_cols) else 'left', size)
    fix_layout(tb, widths)
    tr0 = tb.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement('w:tblHeader'); th.set(W('val'), 'true'); tr0.append(th)
    # gộp ô dọc
    for j in merge_cols:
        i = 1
        while i <= len(rows):
            k = i
            while k + 1 <= len(rows) and rows[k][j] is None:
                k += 1
            if k > i:
                tb.cell(i, j).merge(tb.cell(k, j))
                # ô gộp có thể dư đoạn trống
                c = tb.cell(i, j)
                for p in c.paragraphs[1:]:
                    if not p.text.strip():
                        p._p.getparent().remove(p._p)
            i = k + 1
    # bỏ cantSplit ở hàng có ô gộp dọc để bảng tự ngắt trang được
    el = tb._tbl
    el.getparent().remove(el)
    return el


def box(title, text, width=FULLW):
    """hộp chuỗi nội dung (bảng một ô)"""
    tb = d.add_table(rows=1, cols=1)
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    borders(tb, RED, 8)
    c = tb.rows[0].cells[0]; shade(c, CREAM)
    fill_cell(c, title, True, RED, 'center', 12)
    p = c.add_paragraph(); p.paragraph_format.space_after = Pt(4)
    pc = c.paragraphs[-1]
    pc._p.getparent().remove(pc._p)
    for line in text.split('\n'):
        p = c.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(3); p.paragraph_format.line_spacing = 1.15
        fmt_run(p.add_run(line), 11.5)
    fix_layout(tb, [width])
    el = tb._tbl; el.getparent().remove(el)
    return el


def twin(left, right):
    """hai hộp đặt cạnh nhau (bảng hai ô)"""
    tb = d.add_table(rows=2, cols=2)
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    borders(tb, RED, 8)
    for j, (t, body_) in enumerate((left, right)):
        c = tb.rows[0].cells[j]; shade(c, RED)
        fill_cell(c, t, True, 'FFFFFF', 'center', 12)
        c = tb.rows[1].cells[j]; shade(c, CREAM)
        fill_cell(c, body_, False, None, 'just', 11.5)
    fix_layout(tb, [FULLW / 2, FULLW / 2])
    el = tb._tbl; el.getparent().remove(el)
    return el


def spacer():
    return P('')


def cell_text(tc):
    out = []
    for p in tc.iter(W('p')):
        s = ''
        for x in p.iter():
            if x.tag == W('t'):
                s += x.text or ''
            elif x.tag == W('br'):
                s += '\n'
        out.append(s)
    return '\n'.join(out)


def items(s):
    """tách ô dạng '- a\n - b' thành các dòng '- a'"""
    parts = [x.strip() for x in s.split('\n') if x.strip()]
    res = []
    for x in parts:
        if x.startswith('-'):
            res.append('- ' + x.lstrip('-').strip())
        elif res:
            res[-1] += ' ' + x
        else:
            res.append(x)
    return '\n'.join(res)


# =====================================================================
OUT = []
add = OUT.extend

# ---------- CHƯƠNG III ----------
OUT.append(C(at(3666, 'CHƯƠNG III')))

# ---------- 3.1 ----------
OUT.append(mk('H2', '3.1 Tổng quan kế hoạch tổng thể'))
OUT.append(P(S31['INTRO']))
OUT.append(table(['GIAI ĐOẠN'] + S31['PHASES'], [[lab] + vals for lab, vals in S31['ROWS']],
                 [2.3] + [3.4] * 4, size=10.5))
OUT.append(cap('t31', S31['CAPTION'].split('. ', 1)[1]))
OUT.append(P(S31['OUTRO']))

# ---------- 3.2 ----------
OUT.append(mk('H2', '3.2 Mục đích và mục tiêu'))
OUT.append(mk('H3', '3.2.1 Mục đích'))


def join3(idx):
    parts = [re.sub(r'^•\s+', '', txt(E[i]).strip()) for i in idx]
    parts = [p.rstrip('.') for p in parts]
    s = parts[0] + '; ' + '; '.join(p[0].lower() + p[1:] for p in parts[1:]) + '.'
    return s


at(3724, 'Mục đích ngắn hạn'); at(3730, 'Mục đích dài hạn')
OUT.append(B(join3([3725, 3726, 3727]), 'Mục đích ngắn hạn (09/2026 – 12/2026):'))
OUT.append(B(join3([3731, 3732, 3733]), 'Mục đích dài hạn (sau tháng 12/2026):'))

OUT.append(mk('H3', '3.2.2 Mục tiêu'))
at(3738, 'Mục tiêu định tính')
OUT.append(B(None, 'Mục tiêu định tính:'))
q = [re.sub(r'^•\s+', '', txt(E[i]).strip()).rstrip('.') for i in (3739, 3740, 3741)]
OUT.append(P('Dự án hướng tới ba mục tiêu định tính: ' + q[0][0].lower() + q[0][1:] + '; '
             + q[1][0].lower() + q[1][1:] + '; và ' + q[2][0].lower() + q[2][1:] + '.'))
OUT.append(B(None, 'Mục tiêu định lượng:'))
OUT.append(from_par(3744, 'Mục tiêu định lượng', drop_lead='Mục tiêu định lượng'))
# bảng KPI: dàn lại thành Nhóm mục tiêu | Kênh/hoạt động | KPI | Phương pháp đo lường
kpi_rows, grp = [], None
trs = E[at(3745, None, 'tbl')].findall(W('tr'))[1:]
pend = None
for tr in trs:
    cells = [cell_text(tc) for tc in tr.findall(W('tc'))]
    if len(cells) == 1:
        grp = cells[0].strip(); continue
    if cells[0].strip().endswith(','):          # hàng bị tách đôi khi sang trang
        pend = cells; continue
    if pend:
        cells = [pend[0].strip() + ' ' + cells[0].strip(), pend[1].rstrip() + ' ' + cells[1].strip(),
                 pend[2].rstrip() + ' ' + cells[2].strip()]
        pend = None
    kpi_rows.append([grp, cells[0].strip(), items(cells[1]), items(cells[2])])
# ô nhóm lặp -> None để gộp
prev = None
for r in kpi_rows:
    g = r[0]
    if g == prev:
        r[0] = None
    prev = g
GROUPNAME = {'Tổng thể chiến dịch': 'Tổng thể chiến dịch', 'Hoạt động online': 'Hoạt động online',
             'Hoạt động offline': 'Hoạt động offline', 'Hoạt động khác': 'Hoạt động khác',
             'Khảo sát và đánh giá': 'Khảo sát và đánh giá'}
for r in kpi_rows:
    if r[0] is not None:
        assert r[0] in GROUPNAME, r[0]
OUT.append(table(['NHÓM MỤC TIÊU', 'KÊNH / HOẠT ĐỘNG', 'KPI', 'PHƯƠNG PHÁP ĐO LƯỜNG'], kpi_rows,
                 [2.6, 3.4, 6.1, 3.8], label_cols=1, merge_cols=(0,), size=10.5))
OUT.append(cap('kpi', 'Mục tiêu định lượng của chiến dịch', old=9))

# ---------- 3.3 ----------
OUT.append(mk('H2', '3.3 Chiến lược'))
OUT.append(mk('H3', '3.3.1 Chiến lược kênh tích hợp'))
OUT.append(P('Dự án kết hợp bốn nhóm kênh: kênh sở hữu (Owned Media), kênh lan tỏa (Earned Media), kênh đối tác '
             '(Partnership Media) và kênh trải nghiệm trực tiếp (On-ground Media). Kênh sở hữu là nền tảng truyền thông '
             'trung tâm; kênh lan tỏa và kênh đối tác giúp mở rộng phạm vi tiếp cận và tăng độ tin cậy; kênh trải nghiệm '
             'trực tiếp tạo điểm chạm để công chúng trẻ được xem, tham gia và cổ vũ. Truyền thông trả phí (Paid Media) '
             'chỉ được xây dựng như một phương án dự phòng.'))
OUT.append(P('Fanpage Facebook “Tam Linh Vũ Khúc” là kênh chính, nơi đăng tải nội dung chuyên sâu, lịch trình, thông tin '
             'giải đấu và tương tác trực tiếp với cộng đồng. TikTok là kênh vệ tinh giúp nội dung lan rộng ra ngoài cộng '
             'đồng sẵn có bằng video ngắn. Fanpage và TikTok của FPTU Cóc Gia Đường Club đăng song song các nội dung chính '
             'của giải đấu.'))
OUT.append(P('Bên cạnh truyền thông số, giải “Thiên Linh Tranh Vũ” tại Omega Hub và booth “Tam Linh Kỳ Nguyện” tại sảnh '
             'Alpha, sảnh Delta là các điểm chạm trực tiếp, giúp công chúng đi từ xem nội dung đến trực tiếp tham gia.'))
OUT.append(from_par(3900, 'Chiến dịch tối ưu từng nền tảng'))
# bảng kênh: Nhóm kênh | Kênh | Vai trò chiến lược
tr = E[at(3901, None, 'tbl')].findall(W('tr'))
grid = [[cell_text(tc).strip() for tc in r.findall(W('tc'))] for r in tr]
assert len(grid[0]) == 4 and grid[0][0].startswith('Kênh sở hữu'), grid[0]
ch_rows = []
for j in range(4):
    chans = [grid[k][j] for k in range(2, len(grid)) if j < len(grid[k]) and grid[k][j]]
    for n, ch in enumerate(chans):
        ch_rows.append([grid[0][j].replace('(On- ground', '(On-ground') if n == 0 else None, ch,
                        grid[1][j] if n == 0 else None])
OUT.append(table(['NHÓM KÊNH', 'KÊNH', 'VAI TRÒ CHIẾN LƯỢC'], ch_rows, [3.6, 6.3, 6.0],
                 merge_cols=(0, 2), size=10.5))
OUT.append(cap('kenh', 'Hệ thống kênh truyền thông tích hợp của chiến dịch'))
OLD_FIG18 = 'kenh'

OUT.append(mk('H3', '3.3.2 Chiến lược nội dung'))
OUT.append(LBL('Ý tưởng lớn (Big Idea)', underline=False))
OUT.append(from_par(3752, 'Lân Sư Rồng là nơi hội tụ'))
OUT.append(LBL('Câu chuyện thương hiệu (Back Story)', underline=False))
OUT.append(from_par(3754, 'Từ bao đời nay'))
OUT.append(LBL('Thông điệp chủ đạo (Key Message)', underline=False))
at(3757, '“TOUCH THE THREE')
OUT.append(table(['“CHẠM TAM LINH”', '“VINH TÂM SỨC”'], [[
    'Gợi lên hành động “chạm”, tức là tiếp cận gần hơn và sâu hơn với ba linh vật Lân, Sư, Rồng. Đây là lời mời công '
    'chúng bước qua những màn trình diễn rực rỡ trong dịp lễ hội để chạm tới chiều sâu của bộ môn: kỹ thuật, tính kỷ '
    'luật, tinh thần đồng đội và những câu chuyện hậu trường ít được biết đến.',
    'Thể hiện sự tôn vinh tâm huyết và công sức của những con người đứng sau ba linh vật. Đó là sự tỉ mỉ của nghệ nhân '
    'nơi xưởng nghề, mồ hôi và chấn thương của vận động viên trên sàn tập, sự tận tụy của huấn luyện viên trong hành '
    'trình truyền dạy thế hệ kế cận.']], [FULLW / 2, FULLW / 2], label_cols=0, size=11))
OUT.append(cap('km', 'Thông điệp chủ đạo “Chạm Tam Linh, Vinh Tâm Sức” (Touch the three spirits, honor the devotion behind)'))
OUT.append(from_par(3759, '“Chạm Tam Linh, Vinh Tâm Sức” là lời kêu gọi'))

OUT.append(LBL('Định hướng nội dung', underline=False))
OUT.append(P('Chiến lược nội dung của “Tam Linh Vũ Khúc” được xây dựng từ kết quả nghiên cứu đối tượng (mục 2.4): công chúng '
             'trẻ không có thái độ tiêu cực với Lân Sư Rồng, rào cản nằm ở cơ hội tiếp xúc và hiểu biết về bộ môn; còn người '
             'làm nghề khổ luyện quanh năm nhưng chỉ được nhìn thấy trong vài ngày lễ hội. Vì vậy, dự án không bắt đầu bằng '
             'việc đưa ngay kiến thức chuyên môn, mà dẫn công chúng đi qua bốn chặng theo mô hình AIDA (mục 2.2.4): tò mò → '
             'tìm hiểu → thấu hiểu → cổ vũ. Mỗi chặng ứng với một giai đoạn của chiến dịch và giải quyết một rào cản khác '
             'nhau của công chúng (' + ref('aida') + ').'))
OUT.append(from_par(3763, 'Toàn bộ nội dung', replace=[('ba nguyên tắc:', 'ba nguyên tắc:')]))
for i in (3764, 3765):
    OUT.append(bullet_from(i))
t3766 = re.sub(r'^•\s+', '', txt(E[at(3766, '•')]).strip())
cut = t3766.index(' Để bảo đảm chất lượng')
OUT.append(B(t3766[:cut]))
AIDA = [
    ['Chuẩn bị\n(tháng 8 – 30/09/2026)\nAttention – Gieo tò mò',
     'Công chúng trẻ gặp Lân Sư Rồng chủ yếu theo mùa: 73,3% liên tưởng bộ môn với Trung Thu, 36,4% với lễ hội truyền '
     'thống, 27,6% với Tết. Người trẻ lướt nhanh, chỉ dừng lại ở nội dung hấp dẫn, có câu chuyện.',
     'Tạo sự tò mò và ấn tượng thị giác trước ngày ra mắt bằng hình ảnh hậu trường, tên gọi giàu biểu tượng và bộ nhận '
     'diện của dự án.'],
    ['GĐ1 – Tam Linh Điểm Nhãn\n(01/10 – 27/10/2026)\nInterest – Tìm hiểu',
     'Hiểu biết về bộ môn còn hạn chế: Lân Sư Rồng được xếp vào văn hóa lễ hội (42%) hoặc nghệ thuật dân gian (38,8%), '
     'chỉ 1,3% xem đây là môn thể thao có hệ thống thi đấu; 19,1% thấy nội dung về bộ môn khó tiếp cận.',
     'Cung cấp kiến thức nền bằng định dạng ngắn, trực quan; giải đáp những hiểu lầm phổ biến để công chúng hiểu đúng '
     'hơn về Lân Sư Rồng như một bộ môn nghệ thuật – thể thao.'],
    ['GĐ2 – Tam Linh Bách Luyện\n(28/10 – 06/11/2026)\nDesire – Thấu hiểu',
     'Công chúng chỉ thấy vài phút trình diễn; quá trình khổ luyện và những người đứng sau ít được biết đến (“Chúng tôi '
     'khổ luyện quanh năm, nhưng chỉ được nhìn thấy trong vài ngày lễ hội”).',
     'Kể câu chuyện của vận động viên, huấn luyện viên và nghệ nhân để tạo kết nối cảm xúc, khiến công chúng mong muốn '
     'trực tiếp cổ vũ các đoàn.'],
    ['GĐ3 – Tam Linh Hiển Hách\n(07/11 – 12/12/2026)\nAction – Cổ vũ',
     'Rào cản nằm ở cơ hội tiếp xúc: 42,7% cho rằng “chưa có nhiều hoạt động trải nghiệm”; 46,4% chọn hoạt động trải '
     'nghiệm là yếu tố giúp họ gắn kết với bộ môn.',
     'Tạo “hành lang hành động” rõ ràng: mời công chúng đến sân đấu, gửi lời chúc, đổi frame avatar, chia sẻ nội dung; '
     'sau giải tri ân và tổng kết để giữ giá trị của dự án.'],
]
OUT.append(table(['GIAI ĐOẠN', 'THÁCH THỨC CỦA CÔNG CHÚNG', 'VAI TRÒ CHIẾN LƯỢC'], AIDA, [4.0, 6.0, 5.9], size=10.5))
OUT.append(cap('aida', 'Vai trò chiến lược của từng giai đoạn nội dung theo mô hình AIDA'))

OUT.append(LBL('3.3.2.1 Giai đoạn Chuẩn bị – Attention: Gieo tò mò'))
OUT.append(LBL('Nội dung chủ đạo:', underline=False, rest='chuỗi bài hint và bài coming soon dự án.'))
OUT.append(P('Vai trò của giai đoạn đầu không chỉ là giới thiệu dự án mà là khiến công chúng dừng lại trước một bộ môn họ '
             'vốn chỉ gặp vài ngày trong năm. Nghiên cứu của nhóm cho thấy người trẻ không thờ ơ với Lân Sư Rồng, nhưng '
             'thường chỉ gắn bộ môn với dịp Trung Thu, Tết và lướt qua những nội dung không có câu chuyện.'))
OUT.append(P('Vì vậy, nội dung giai đoạn này bắt đầu từ hình ảnh cận cảnh buổi tập, mặt trống, đầu lân khi dự án chưa công '
             'bố, cùng tên gọi và bộ nhận diện giàu biểu tượng, để gieo sự tò mò trước ngày ra mắt chính thức. Khi công chúng '
             'đã chú ý, chiến dịch chuyển sang cung cấp kiến thức ở giai đoạn sau.'))
OUT.append(LBL('3.3.2.2 Giai đoạn 1: Tam Linh Điểm Nhãn – Interest: Tìm hiểu'))
OUT.append(LBL('Trụ cột nội dung:', underline=False, rest='Giáo dục, Giải trí, Quảng bá.'))
OUT.append(P('Sau khi thu hút được sự chú ý, vấn đề cần giải quyết là khoảng cách giữa “đã từng thấy” và “hiểu về bộ môn”. '
             'Khảo sát cho thấy chỉ 1,3% người trả lời xem Lân Sư Rồng là môn thể thao có hệ thống thi đấu, và 19,1% thấy '
             'nội dung về bộ môn khó tiếp cận.'))
OUT.append(P('Vai trò của giai đoạn này là biến sự tò mò thành mong muốn tìm hiểu. Kiến thức chuyên môn về nhạc cụ, kỹ thuật, '
             'nghi thức và các bài múa được chuyển thành video ngắn, hình ảnh trực quan và cách đặt vấn đề gần gũi '
             '(“hiểu lầm”, “fact”, “POV”), có cố vấn chuyên môn kiểm duyệt.'))
OUT.append(LBL('3.3.2.3 Giai đoạn 2: Tam Linh Bách Luyện – Desire: Thấu hiểu'))
OUT.append(LBL('Trụ cột nội dung:', underline=False, rest='Truyền cảm hứng, Kết nối.'))
OUT.append(P('Hiểu về bộ môn chưa đủ để công chúng muốn đồng hành cùng người làm nghề. Giai đoạn này chuyển trọng tâm từ '
             'kiến thức sang con người: mồ hôi, chấn thương và sự kiên trì của vận động viên, công việc tỉ mỉ của nghệ nhân '
             'chế tác và sự tận tụy của huấn luyện viên.'))
OUT.append(P('Vai trò của giai đoạn là tạo kết nối cảm xúc giữa công chúng và người làm nghề, khơi dậy niềm tự hào của cộng '
             'đồng Lân Sư Rồng, để công chúng mong muốn trực tiếp cổ vũ các vận động viên tại giải đấu.'))
OUT.append(LBL('3.3.2.4 Giai đoạn 3: Tam Linh Hiển Hách – Action: Cổ vũ'))
OUT.append(LBL('Trụ cột nội dung:', underline=False, rest='Quảng bá, Kết nối, Tri ân.'))
OUT.append(P('Giai đoạn cuối giải quyết khoảng cách giữa “quan tâm” và “hành động”. Khảo sát cho thấy rào cản lớn nhất của '
             'người trẻ là cơ hội tiếp xúc: 42,7% cho rằng “chưa có nhiều hoạt động trải nghiệm” và 66,9% rất sẵn sàng '
             'hoặc có thể tham gia một sự kiện Lân Sư Rồng.'))
OUT.append(P('Vì vậy, giai đoạn này biến khán giả thành người đồng hành: đến sân đấu cổ vũ, gửi lời chúc, đổi frame avatar '
             'và chia sẻ khoảnh khắc tại giải. Sau ngày thi đấu, chuỗi tri ân và nội dung tổng kết ghi nhận những người đã '
             'đồng hành và tạo tiền đề để giải được duy trì qua các năm.'))
OUT.append(LBL('3.3.2.5 Tóm tắt chiến lược nội dung'))
OUT.append(P('Bốn chặng không phải các nhóm nội dung tách rời mà nối thành một hành trình liên tục: chỉ biết Lân Sư Rồng '
             'theo mùa → tò mò → hiểu về bộ môn → thấu hiểu người làm nghề → trực tiếp cổ vũ và lan tỏa. Xuyên suốt hành '
             'trình, dự án dùng bốn phương thức nội dung sau:'))
add(T(3896, 3898, 'ptnd', 'Các phương thức nội dung xuyên suốt chiến dịch'))
OUT.append(P('Đây là cơ sở để lựa chọn các chuỗi nội dung và hoạt động cụ thể theo chức năng của từng giai đoạn ở mục 3.4.'))

OUT.append(mk('H3', '3.3.3 Chiến lược trải nghiệm'))
OUT.append(P('Dự án áp dụng vòng trải nghiệm online – trực tiếp – online. Nội dung trên fanpage và TikTok mời người theo dõi '
             'đến booth “Tam Linh Kỳ Nguyện” tại sảnh Alpha, sảnh Delta và sau đó đến sân đấu tại Omega Hub, chuyển hành vi từ '
             'không gian số sang trải nghiệm thực tế. Ngược lại, hình ảnh, lời chúc và khoảnh khắc khán giả tự ghi lại tại '
             'sự kiện quay về các nền tảng số dưới dạng UGC, recap và bài tri ân.'))
OUT.append(P('Mỗi hoạt động trực tiếp giữ một chức năng riêng: buổi giới thiệu tại các lớp võ và CLB trong trường là điểm '
             'tiếp xúc đầu tiên với sinh viên; booth “Tam Linh Kỳ Nguyện” là điểm chạm nhẹ, nơi công chúng viết lời chúc '
             'được in lên cờ trao cho các đoàn; giải “Thiên Linh Tranh Vũ” là nơi công chúng trực tiếp xem và cổ vũ người '
             'làm nghề, còn các đoàn có một sân chơi để được nhìn nhận như vận động viên. Như vậy, hoạt động trực tiếp '
             'không phải các sự kiện riêng lẻ mà là một phần của hành trình truyền thông chung.'))
OUT.append(LBL('Liên kết biểu tượng trong không gian trải nghiệm', underline=False))
OUT.append(from_par(3889, 'Chiến dịch sử dụng các biểu tượng'))
OUT.append(from_par(3893, 'Thiết kế không gian và vật phẩm'))

# ---------- 3.4 ----------
OUT.append(mk('H2', '3.4 Chiến thuật'))
OUT.append(P('Chiến thuật truyền thông của dự án được tổng hợp trong ' + ref('ctt') + ' và trình bày chi tiết theo hai '
             'nhóm: chiến thuật kênh (mục 3.4.1) và chiến thuật nội dung (mục 3.4.2).'))
add(T(3905, 3907, 'ctt'))
OUT.append(mk('H3', '3.4.1 Chiến thuật kênh'))
OUT.append(LBL('3.4.1.1 Kênh chính'))
OUT.append(from_par(3877, '•', drop_lead='Facebook'))
add(T(3940, 3942, 'fp'))
OUT.append(P('Để bảo đảm chất lượng và tính thống nhất, ban truyền thông xây dựng bộ hướng dẫn nội dung bài đăng Facebook '
             '(' + ref('hdfb') + ') và hệ thống trụ cột nội dung của fanpage (' + ref('cpfb') + ').'))
add(T(3769, 3768, 'hdfb'))
OUT.append(from_par(3776, 'Bên cạnh bộ hướng dẫn trên'))
OUT.append(from_par(3778, 'Nội dung của dự án được xây dựng quanh sáu trụ cột'))
add(T(3782, 3781, 'cpfb'))

OUT.append(LBL('3.4.1.2 Kênh hỗ trợ'))
OUT.append(P('Bên cạnh kênh chính, dự án dùng các kênh hỗ trợ để mở rộng điểm chạm và đưa nội dung ra ngoài cộng đồng sẵn có.'))
OUT.append(B(None, 'TikTok “Tam Linh Vũ Khúc”:'))
OUT.append(from_par(3878, '•', drop_lead='TikTok'))
add(T(3972, 3974, 'tt'))
add(T(3772, 3771, 'hdtt'))
add(T(3786, 3785, 'cptt'))
OUT.append(from_par(3787, 'Tên chuỗi “Tam Linh Khí Fact”'))
OUT.append(B(None, 'Kênh trải nghiệm trực tiếp:'))
OUT.append(from_par(3880, '•', drop_lead='Sự kiện trực tiếp/Trải nghiệm trực tiếp'))
OUT.append(from_par(3881, 'Vì vậy, tổ chức sự kiện'))
OUT.append(C(at(3883, None, 'tbl')))
OUT.append(cap('offk', 'Các kênh truyền thông offline khác'))
OUT.append(B(None, 'Kênh lan tỏa (Earned Media) và bảo trợ truyền thông:'))
OUT.append(P('Dự án mời các đơn vị bảo trợ truyền thông, các đoàn tham gia giải và kênh của nhà trường chia sẻ về các hoạt '
             'động chính, nhằm tăng độ tin cậy và mở rộng phạm vi tiếp cận (' + ref('earned') + ', ' + ref('btt') + ').'))
add(T(3998, 4000, 'earned'))
add(T(4007, 4009, 'btt'))
OUT.append(B(None, 'Truyền thông trả phí (Paid Media):'))
OUT.append(from_par(4002, 'Paid Media được xây dựng'))
add(T(4003, 4005, 'paid'))

OUT.append(LBL('3.4.1.3 Kênh lan truyền tự nhiên'))
OUT.append(P('Để tăng tiếp cận tự nhiên, dự án kết hợp nội dung do người dùng tạo (UGC), truyền miệng (WOM), đại sứ truyền '
             'thông và người có ảnh hưởng trong giới Lân Sư Rồng (KOL). Vai trò của từng kênh được tóm tắt dưới đây; kế '
             'hoạch chi tiết ở ' + ref('ugc') + ', ' + ref('wom') + ' và ' + ref('kol') + '.'))
OUT.append(C(at(3885, None, 'tbl')))
OUT.append(cap('khac', 'Vai trò của các kênh lan tỏa và đồng hành'))
add(T(3986, 3988, 'ugc'))
add(T(3990, 3992, 'wom'))
add(T(3994, 3996, 'kol', 'Kế hoạch KOL (đại sứ truyền thông)'))

OUT.append(mk('H3', '3.4.2 Chiến thuật nội dung'))
OUT.append(P('Chiến thuật nội dung của “Tam Linh Vũ Khúc” đi theo nguyên tắc: gieo tò mò trước, cung cấp kiến thức tiếp theo, '
             'kể chuyện người làm nghề để tạo kết nối, rồi mời công chúng hành động. Mỗi chặng của mô hình AIDA gắn với một '
             'nhóm trụ cột nội dung và các chuỗi nội dung có định dạng, giọng văn và thông điệp riêng.'))
CT = [
    ['Chuẩn bị\nAttention', 'Hình ảnh hậu trường, bộ nhận diện (chưa xếp trụ cột riêng trong kế hoạch triển khai) [CẦN XÁC NHẬN]',
     'Hoàn thiện nền tảng dự án và gieo sự tò mò ban đầu qua chuỗi bài hint và bài coming soon.'],
    ['GĐ1 – Tam Linh Điểm Nhãn\nInterest', 'Giáo dục, Giải trí, Quảng bá',
     '- Thu hút sự chú ý và giúp giới trẻ hiểu thêm về Lân Sư Rồng.\n- Khơi gợi sự tò mò về những khía cạnh ít được biết '
     'đến của bộ môn.\n- Giới thiệu chủ đề và câu chuyện của chiến dịch.'],
    ['GĐ2 – Tam Linh Bách Luyện\nDesire', 'Truyền cảm hứng, Kết nối',
     '- Chuyển từ sự tò mò sang hiểu biết sâu hơn, tạo kết nối cảm xúc với người làm nghề.\n- Giúp công chúng nhìn thấy '
     'mồ hôi, chấn thương và sự kiên trì phía sau mỗi màn trình diễn.\n- Khơi dậy niềm tự hào của cộng đồng Lân Sư Rồng.'],
    ['GĐ3 – Tam Linh Hiển Hách\nAction', 'Quảng bá, Kết nối, Tri ân',
     '- Biến khán giả thành người đồng hành, cùng cổ vũ và lan tỏa giải đấu.\n- Thu hút các đoàn tham gia và khán giả đến '
     'trực tiếp sân đấu.\n- Ghi nhận và tri ân những người đã đồng hành, tạo tiền đề duy trì giải đấu qua các năm.'],
]
OUT.append(table(['GIAI ĐOẠN AIDA', 'TRỤ CỘT NỘI DUNG', 'MỤC TIÊU CHIẾN THUẬT'], CT, [3.9, 4.2, 7.8], size=10.5))
OUT.append(cap('ctnd', 'Trụ cột nội dung và mục tiêu chiến thuật theo giai đoạn'))

OUT.append(LBL('3.4.2.1 Giai đoạn Chuẩn bị – Attention: Hé lộ và gieo tò mò'))
OUT.append(P('Ở giai đoạn đầu, chiến thuật nội dung tập trung tạo sự tò mò và ấn tượng thị giác thay vì đưa ngay kiến thức '
             'về bộ môn. Dự án triển khai đồng thời các hoạt động sau:'))
for i in (3451, 3452, 3453):
    t = txt(E[at(i, '-')]).strip().lstrip('-').strip()
    lead, rest = t.split(':', 1)
    OUT.append(B(rest.strip(), lead + ':'))
OUT.append(from_par(3890, 'Xây dựng bộ nhận diện (Key Visual)',
                    replace=[('của dự án.', 'của dự án. Chi tiết thiết kế bộ nhận diện được trình bày ở mục 4.3.2.')]))

OUT.append(LBL('3.4.2.2 Giai đoạn 1: Tam Linh Điểm Nhãn – Interest: Làm quen và tìm hiểu'))
OUT.append(LBL('Trụ cột nội dung:', underline=False, rest='Giáo dục, Giải trí, Quảng bá.'))
OUT.append(P('Sau khi thu hút được sự chú ý, chiến thuật nội dung chuyển sang cung cấp kiến thức theo hướng vừa học vừa '
             'giải trí: kiến thức chuyên môn được rút gọn thành video ngắn, hình ảnh trực quan, có cố vấn chuyên môn kiểm '
             'duyệt. Các chuỗi nội dung chính gồm:'))
OUT.append(box('Chuỗi short video “Tam Linh Khí Fact”',
               'Video TikTok/Reels dưới 60 giây, POV, infographic, giải đáp những hiểu lầm phổ biến và giới thiệu kiến thức '
               'nền về bộ môn như nghi thức Khai quang Điểm nhãn, bộ nhạc cụ trống – xã – lố, đầu sư tử cổ truyền miền Bắc. '
               'Chuỗi có người dẫn video (VJ) theo bộ hướng dẫn riêng (' + ref('vj') + ').'))
OUT.append(spacer())
OUT.append(box('Cuộc thi thiết kế cờ “Tam Linh Khắc Họa”',
               'Cuộc thi với chủ đề “Lân Sư Rồng trong văn hóa truyền thống Việt Nam”, mời các cá nhân sáng tạo dựa trên ba '
               'linh vật Lân – Sư – Rồng. Tác phẩm đạt giải Nhất được in thành cờ và trao cho các đoàn tại giải “Thiên Linh '
               'Tranh Vũ”. Ngày 20/10/2026, nhóm chuyển hoạt động thành “Tam Linh Kỳ Nguyện” để mọi người có thể tham gia '
               'bằng lời chúc gửi các đoàn.'))
add(T(3775, 3774, 'vj'))

OUT.append(LBL('3.4.2.3 Giai đoạn 2: Tam Linh Bách Luyện – Desire: Kết nối và thấu hiểu'))
OUT.append(LBL('Trụ cột nội dung:', underline=False, rest='Truyền cảm hứng, Kết nối.'))
OUT.append(P('Ở giai đoạn này, chiến thuật nội dung chuyển kiến thức thành sự đồng cảm. Nội dung không còn giải thích kỹ '
             'thuật mà kể về con người phía sau màn trình diễn, để công chúng mong muốn trực tiếp cổ vũ các vận động viên. '
             'Các chuỗi nội dung gồm:'))
OUT.append(box('Phim tài liệu “Tam Linh Bách Luyện”',
               'Bộ phim được kể bởi chính người trong nghề, ghi lại hành trình khổ luyện quanh năm của vận động viên và sự tỉ '
               'mỉ trong từng chiếc đầu lân của nghệ nhân. Phim được phát hành cùng poster, teaser, trailer, chuỗi bài đếm '
               'ngược và các video trích đoạn cho TikTok, Facebook Reels.'))
OUT.append(spacer())
OUT.append(box('Booth “Tam Linh Kỳ Nguyện”',
               'Sinh viên, giảng viên viết lời chúc để in lên cờ cổ vũ trao cho các đoàn, tạo sợi dây gắn kết cá nhân giữa '
               'công chúng và vận động viên trước giải đấu. Booth đặt tại sảnh Alpha (26/10) và sảnh Delta (27/10).'))
OUT.append(P('Song song với các chuỗi nội dung, dự án khuyến khích UGC: các đoàn tự quay video giới thiệu, khán giả chia sẻ '
             'hình ảnh, lời chúc kèm hashtag #TamLinhVuKhuc và #ThienLinhTranhVu2026.'))

OUT.append(LBL('3.4.2.4 Giai đoạn 3: Tam Linh Hiển Hách – Action: Cổ vũ và lan tỏa'))
OUT.append(LBL('Trụ cột nội dung:', underline=False, rest='Quảng bá, Kết nối, Tri ân.'))
OUT.append(P('Giai đoạn cuối tập trung chuyển sự quan tâm thành hành động cụ thể. Nội dung dẫn công chúng đến sân đấu, mời '
             'chia sẻ và lan tỏa giải đấu, rồi tri ân những người đã đồng hành. Các chuỗi nội dung gồm:'))
OUT.append(box('Trend “Khi hùng âm Tam Linh vang dội” và chuỗi POV “Khi tôi trở thành…”',
               'Video trend và POV trên TikTok để người xem “nhập vai” người múa đầu Lân, múa Rồng, đánh trống, khuyến khích '
               'cộng đồng tự sáng tạo nội dung với các yếu tố của bộ môn.'))
OUT.append(spacer())
OUT.append(box('Nội dung theo thời điểm (Moment Marketing)',
               'Nội dung gắn với Ngày Nhà giáo Việt Nam 20/11 (tôn vinh “người truyền lửa”), Ngày Văn hóa Việt Nam 24/11 và '
               'các mốc đếm ngược đến giải “Thiên Linh Tranh Vũ”.'))
OUT.append(P('Dự án áp dụng chiến thuật kết nối hai chiều online – offline:'))
OUT.append(twin(('Online → Offline',
                 'Người theo dõi fanpage và TikTok được mời đến booth “Tam Linh Kỳ Nguyện” tại sảnh Alpha, Delta và sau đó '
                 'đến sân đấu tại Omega Hub. Lời kêu gọi hành động: “Đăng ký tham gia THIÊN LINH TRANH VŨ”, “Đến Omega Hub '
                 'ngày 22/11”, “Theo dõi live update”, “Đổi frame avatar”.'),
                ('Offline → Online',
                 'Các đoàn tự quay video giới thiệu (dọc 9:16, 13–15 giây, mặc đồng phục đoàn); khán giả chia sẻ hình ảnh, '
                 'lời chúc kèm hashtag #TamLinhVuKhuc và #ThienLinhTranhVu2026; live update trong ngày thi đấu.')))
OUT.append(cap('o2o', 'Chiến thuật kết nối hai chiều online – offline'))
OUT.append(P('Sau ngày thi đấu, dự án đăng chuỗi bài tri ân các đoàn, trọng tài, nhà tài trợ và Ban Tổ chức cùng video '
             'recap, khép lại hành trình và giữ giá trị của dự án với cộng đồng Lân Sư Rồng.'))

OUT.append(LBL('3.4.2.5 Hướng dẫn sản xuất video'))
OUT.append(P('Các video của dự án được sản xuất theo định dạng, phong cách hình ảnh, âm thanh và nhận diện thống nhất như sau:'))
add(T(3853, 3852, 'video'))
for h, a, b in [(3854, 3855, 3857), (3858, 3859, 3861), (3862, 3863, 3866), (3867, 3868, 3871)]:
    lab = re.sub(r'\s*\(.*\)$', '', txt(E[h]).strip())
    OUT.append(B(None, lab + ':'))
    for i in range(a, b + 1):
        OUT.append(bullet_from(i))

# ---------- 3.5 ----------
OUT.append(mk('H2', '3.5 Tiến độ và các mốc chính'))
OUT.append(from_par(4032, 'Kế hoạch truyền thông của chiến dịch'))
OUT.append(P('Ba giai đoạn truyền thông chính lần lượt gắn với các nhóm trụ cột nội dung: Giáo dục – Giải trí – Quảng bá → '
             'Truyền cảm hứng – Kết nối → Quảng bá – Kết nối – Tri ân.'))
OUT.append(mk('H3', '3.5.1 Tiến độ tổng thể'))
dp = [[cell_text(tc).strip() for tc in r.findall(W('tc'))] for r in E[at(4033, None, 'tbl')].findall(W('tr'))]
assert dp[1][0] == 'Giai đoạn' and dp[3][0].startswith('Hoạt động') and dp[7][0].startswith('Chiến thuật'), [r[0] for r in dp]
TL = [
    ['Chuẩn bị\n08/09 – 30/09/2026 [CẦN XÁC NHẬN DỮ LIỆU]',
     'Hoàn thiện nền tảng dự án',
     '- Hoàn thiện hồ sơ dự án, hồ sơ tài trợ và bộ nhận diện.\n- Mời đơn vị đồng hành, cố vấn chuyên môn, bảo trợ chuyên '
     'môn và bảo trợ truyền thông.\n- Chuỗi bài hint và bài coming soon dự án.',
     'Ra mắt chuỗi bài hint [CẦN XÁC NHẬN DỮ LIỆU: 20/09 hay 25/09]',
     'Chuẩn bị nền tảng, gieo sự tò mò ban đầu.'],
]
MOC = ['- 01/10: bắt đầu đăng chuỗi “Tam Linh Khí Fact”.\n- 09/10: kick-off cuộc thi “Tam Linh Khắc Họa”.\n- 21/10: dự '
       'kiến công bố kết quả cuộc thi.',
       '- 24/10: đăng poster phim.\n- 26/10, 27/10: booth “Tam Linh Kỳ Nguyện”.\n- 04/11, 20h00: công chiếu phim “Tam Linh '
       'Bách Luyện”.',
       '- 08/11: hé lộ giải.\n- 09/11: kick-off giải.\n- 09 – 10/11: giới thiệu giải tại các CLB.\n- 21 – 22/11: giải “Thiên '
       'Linh Tranh Vũ”.',
       '- 23/11: công bố kết quả chung cuộc.\n- 27/11: video recap toàn giải.\n- 08/12: tổng kết, bàn giao kênh.\n- 12/12: '
       'kết thúc chiến dịch.']
for j in range(1, 5):
    gd = dp[1][j]
    m = re.match(r'^(.*?\))\s*(GĐ\d.*)$', gd)
    role_lab, name_ = (m.group(1), m.group(2)) if m else ('', gd)
    hook = dp[6][j]
    keyname = re.split(r'\s(?=Những|Bộ phim|Thông điệp|Lời cảm ơn)', hook, maxsplit=1)[0]
    split = lambda s: [x.strip(' -') for x in re.split(r'\n|\s-\s', s) if x.strip(' -')]
    TL.append([name_ + '\n' + dp[2][j], keyname,
               items(dp[3][j].replace(' - ', '\n- ')) + '\n**Chiến thuật hỗ trợ:** ' + ', '.join(split(dp[7][j])) + '.',
               MOC[j - 1],
               '**' + role_lab + '**\n' + '\n'.join('- ' + x for x in split(dp[4][j]))])
OUT.append(table(['GIAI ĐOẠN VÀ THỜI GIAN', 'TRỌNG TÂM', 'NỘI DUNG VÀ HOẠT ĐỘNG CHÍNH', 'MỐC QUAN TRỌNG', 'VAI TRÒ'],
                 TL, [2.6, 2.4, 5.0, 3.0, 2.9], size=9.5))
OUT.append(cap('tl', 'Tiến độ tổng thể và các mốc chính của chiến dịch', old=46))

OUT.append(mk('H3', '3.5.2 Kịch bản các hoạt động chính'))
OUT.append(P('Các hoạt động chính được xây dựng với kế hoạch, kịch bản và tiến trình riêng để thống nhất mục tiêu truyền '
             'thông, nội dung, trải nghiệm của công chúng và khâu vận hành. Phần dưới đây trình bày cấu trúc triển khai '
             'chính của từng hoạt động; kinh phí được trình bày ở mục 3.6 và phương án quản lý rủi ro ở mục 3.8.'))

OUT.append(LBL('3.5.2.1 Chuỗi short video “Tam Linh Khí Fact”'))
OUT.append(B('01/10 – 27/10/2026.', 'Thời gian:'))
OUT.append(B('Fanpage và TikTok “Tam Linh Vũ Khúc”.', 'Kênh:'))
OUT.append(B('Nội dung kiến thức chủ đạo của giai đoạn 1, giúp người trẻ tiếp cận Lân Sư Rồng một cách gần gũi và dễ hiểu.',
             'Vai trò:'))
add(T(3947, 3949, 'kf'))

OUT.append(LBL('3.5.2.2 Cuộc thi thiết kế cờ “Tam Linh Khắc Họa”'))
OUT.append(B('09/10 – 21/10/2026 (nhận bài 09 – 18/10; sơ loại 19/10; bình chọn 19 – 20/10; công bố 21/10).', 'Thời gian:'))
OUT.append(B('Fanpage và TikTok “Tam Linh Vũ Khúc”; email nhận bài của dự án.', 'Kênh:'))
OUT.append(B('Hoạt động tương tác chính của giai đoạn 1, mở rộng tiếp cận đến giới trẻ yêu thích thiết kế, sáng tạo.',
             'Vai trò:'))
add(T(3955, 3957, 'tq_tlkh'))
OUT.append(from_par(3958, 'Thể lệ chi tiết', replace=[('phương án quản lý rủi ro và dự trù kinh phí của cuộc thi “Tam Linh '
                                                       'Khắc Họa” được trình bày trong các bảng dưới đây:',
                                                       'của cuộc thi “Tam Linh Khắc Họa” được trình bày trong các bảng dưới '
                                                       'đây:'), ('Thể lệ chi tiết,', 'Thể lệ chi tiết và')]))
add(T(3959, 3961, 'tl_tlkh'))
add(T(3962, 3964, 'kh_tlkh'))

OUT.append(LBL('3.5.2.3 Booth “Tam Linh Kỳ Nguyện” và truyền thông tại CLB'))
OUT.append(B('Booth: 26/10/2026 (sảnh Alpha) và 27/10/2026 (sảnh Delta); giới thiệu giải tại CLB: 09 – 10/11/2026.',
             'Thời gian:'))
OUT.append(B('Trường Đại học FPT Hà Nội.', 'Địa điểm:'))
OUT.append(B('Điểm chạm trực tiếp đầu tiên với sinh viên, giảng viên; thu lời chúc để in lên cờ trao cho các đoàn tại giải.',
             'Vai trò:'))
OUT.append(from_par(3933, '•', drop_lead='Hoạt động hỗ trợ (Supporting Activities)'))
OUT.append(P('Hành trình tại booth gồm: xem ấn phẩm giới thiệu dự án và giải đấu → viết lời chúc gửi các đoàn → nhận bánh '
             'kẹo cảm ơn → lời chúc được kiểm duyệt và in lên mặt sau cờ “Tam Linh Kỳ Nguyện”, trao cho các đoàn trong '
             'nghi thức khai mạc giải. Tại các CLB, nhóm giới thiệu ngắn về giải kèm video trích đoạn phim “Tam Linh Bách '
             'Luyện” và thông tin thời gian, địa điểm giải.'))

OUT.append(LBL('3.5.2.4 Phim tài liệu “Tam Linh Bách Luyện”'))
OUT.append(B('Tháng 9 – 06/11/2026; công chiếu 20h00 ngày 04/11/2026.', 'Thời gian:'))
OUT.append(B('Xưởng chế tác và sân tập các đoàn miền Bắc (quay); fanpage “Tam Linh Vũ Khúc” (công chiếu).', 'Địa điểm:'))
OUT.append(B('Nội dung trọng tâm của giai đoạn 2, tạo kết nối cảm xúc giữa công chúng và người làm nghề.', 'Vai trò:'))
add(T(3951, 3953, 'phim'))

OUT.append(LBL('3.5.2.5 Giải “Thiên Linh Tranh Vũ”'))
OUT.append(B('21/11/2026 (kiểm lục và tổng duyệt); 22/11/2026 (thi đấu chính thức, 09:00 – 18:00).', 'Thời gian:'))
OUT.append(B('Tòa nhà Omega Hub, Trường Đại học FPT Hà Nội.', 'Địa điểm:'))
OUT.append(B('Hoạt động trọng tâm của giai đoạn 3 và là điểm chạm trực tiếp cuối cùng của hành trình truyền thông.',
             'Vai trò:'))
add(T(3912, 3914, 'tq_giai'))
OUT.append(from_par(3915, 'Kế hoạch triển khai chi tiết'))
add(T(3916, 3918, 'kh_giai'))
OUT.append(from_par(3919, 'Tiến trình chi tiết'))
add(T(3920, 3922, 'tt_giai'))

OUT.append(LBL('3.5.2.6 Giai đoạn khép lại chiến dịch (23/11 – 12/12/2026)'))
OUT.append(from_par(4037, 'Sau ngày thi đấu', replace=[('(cột cuối Bảng 46)', '(' + ref('tl') + ')')]))
add(T(4040, 4039, 'khep'))
OUT.append(from_par(4041, 'Người phụ trách'))

# ---------- 3.6 ----------
OUT.append(mk('H2', '3.6 Ngân sách và phân bổ nguồn lực'))
t4021 = txt(E[at(4021, 'Tổng dự trù kinh phí')]).strip()
k = t4021.index(' Để bảo đảm nguồn lực')
OUT.append(P(t4021[:k]))
OUT.append(P(t4021[k + 1:]))
OUT.append(mk('H3', '3.6.1 Cơ cấu ngân sách dự kiến'))
NS = [
    ['1', 'Giải “Thiên Linh Tranh Vũ”',
     'Sân khấu và kỹ thuật; chuyên môn (trọng tài); giải thưởng và vinh danh; đại biểu và hậu cần; nhân sự Ban Tổ chức; '
     'chương trình và truyền thông',
     '114.170.000',
     'Nhà trường và Chương trình Phát triển Cá nhân Trường Đại học FPT hỗ trợ 49.500.000 đồng; phần còn lại '
     '(64.670.000 đồng) cân đối từ nguồn tài trợ và ngân sách của Ban Tổ chức.'],
    ['2', 'Phim tài liệu “Tam Linh Bách Luyện”', 'Quay, dựng; xăng xe; đèn; ăn uống; cảm ơn bối cảnh', '12.707.400',
     'Bối cảnh quay do MPM Store và Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội hỗ trợ.'],
    ['3', 'Cuộc thi “Tam Linh Khắc Họa”', 'Giải thưởng', '5.000.000',
     '[CẦN XÁC NHẬN DỮ LIỆU: bảng kinh phí cuộc thi ghi 5.500.000 đồng]'],
    ['4', 'Thiết kế Key Visual', 'Thiết kế KV demo; thiết kế KV chính thức', '12.500.000', '[CẦN BỔ SUNG]'],
    ['5', 'Booth truyền thông offline “Tam Linh Kỳ Nguyện”',
     'Bình nước; in ấn booth và vận chuyển; ghim; giấy note; bút; bánh kẹo', '4.736.262',
     'Mặt bằng, bàn ghế, khung backdrop do nhà trường hỗ trợ. [CẦN XÁC NHẬN DỮ LIỆU: bảng kinh phí hoạt động hỗ trợ có '
     'thêm in cờ “Tam Linh Kỳ Nguyện” 3.135.000 đồng]'],
    ['', 'TỔNG DỰ TRÙ', '', '149.113.662', ''],
]
OUT.append(table(['STT', 'HẠNG MỤC', 'THÀNH PHẦN CHI PHÍ', 'NGÂN SÁCH DỰ KIẾN (đồng)', 'NGUỒN LỰC'], NS,
                 [1.1, 3.2, 4.4, 2.6, 4.6], label_cols=2, center_cols=(3,), size=10.5))
OUT.append(cap('ns', 'Cơ cấu ngân sách dự kiến của dự án', old=44))

OUT.append(mk('H3', '3.6.2 Chi tiết các nhóm chi phí chính'))
OUT.append(P('Mỗi hạng mục lớn được chia thành các khoản chi nhỏ, có số lượng, đơn giá và ghi chú nguồn hỗ trợ, để nhóm theo '
             'dõi sát từng khoản và nhận diện phần được hỗ trợ bằng cơ sở vật chất, dịch vụ hoặc do nhóm tự thực hiện.'))
OUT.append(B(None, 'Chi phí giải “Thiên Linh Tranh Vũ”:'))
OUT.append(from_par(3928, 'Dự trù kinh phí tổ chức giải'))
add(T(3929, 3931, 'cp_giai'))
OUT.append(from_par(3932, 'Bằng chữ'))
OUT.append(B(None, 'Chi phí hoạt động hỗ trợ (booth “Tam Linh Kỳ Nguyện”, truyền thông tại CLB):'))
# tách bảng 24 cũ: phần A (kinh phí) và phần B (rủi ro, đưa sang 3.8)
t24 = C(at(3935, None, 'tbl'))
rows24 = t24.findall(W('tr'))
first = lambda tr: cell_text(tr.findall(W('tc'))[0]).strip()
iA = [k for k, r in enumerate(rows24) if first(r) == 'A'][0]
iB = [k for k, r in enumerate(rows24) if first(r) == 'B'][0]
risk24 = copy.deepcopy(t24)
for r in rows24[iB:]:
    t24.remove(r)
t24.remove(rows24[iA])
rr = risk24.findall(W('tr'))
hdr = copy.deepcopy(rr[0])
for r in rr[:iB + 1]:
    risk24.remove(r)
for tc, newt in zip(hdr.findall(W('tc')), ['STT', 'Rủi ro', 'Mức độ', 'Phương án xử lý']):
    ts = list(tc.iter(W('t')))
    ts[0].text = newt
    for x in ts[1:]:
        x.text = ''
risk24.find(W('tblGrid')).addnext(hdr) if risk24.find(W('tblGrid')) is not None else risk24.insert(1, hdr)
OUT.append(t24)
OUT.append(cap('cp_ht', 'Dự trù kinh phí hoạt động hỗ trợ', old=24))
OUT.append(B(None, 'Chi phí cuộc thi “Tam Linh Khắc Họa”:'))
add(T(3968, 3970, 'cp_tlkh'))
OUT.append(B(None, 'Chi phí hoạt động truyền thông online:'))
add(T(3980, 3982, 'cp_on'))
OUT.append(from_par(3983, 'Ghi chú'))
OUT.append(B(None, 'Chi phí hoạt động truyền thông khác:'))
add(T(4011, 4013, 'cp_khac'))

OUT.append(mk('H3', '3.6.3 Quản lý và kiểm soát chi phí'))
OUT.append(P('Nhóm cam kết kiểm soát chặt chẽ chi phí và tối ưu nguồn lực trong quá trình triển khai. Mỗi khoản chi được gắn '
             'với một hạng mục và một hoạt động cụ thể trong các bảng dự trù ở mục 3.6.2. Sau giải đấu, việc tổng hợp số '
             'liệu và quyết toán kinh phí do Nguyễn Minh Trang và Ngô Bảo Ngân phụ trách (' + ref('khep') + '). '
             '[CẦN BỔ SUNG: cách theo dõi chi tiêu trong quá trình triển khai, ví dụ sổ chi, chứng từ, người duyệt chi.]'))
OUT.append(LBL('Đánh giá phân bổ ngân sách', underline=False))
OUT.append(P('Trong tổng dự trù 149.113.662 đồng, giải “Thiên Linh Tranh Vũ” chiếm 114.170.000 đồng, tương đương khoảng 76,6%. '
             'Cách phân bổ này phản ánh định hướng của dự án: nội dung số dẫn dắt công chúng, còn sân đấu là điểm chạm '
             'trực tiếp để tôn vinh người làm nghề. Phần còn lại (34.943.662 đồng, khoảng 23,4%) dành cho phim tài liệu, '
             'cuộc thi, thiết kế bộ nhận diện và booth, bảo đảm truyền thông được duy trì trước, trong và sau giải đấu.'))

OUT.append(mk('H3', '3.6.4 Nhân sự'))
OUT.append(from_par(4024, 'Nhóm dự án gồm bốn sinh viên'))
tp = C(at(4025, None, 'tbl'))
at(4026, None); at(4027, None, 'tbl')
for r in copy.deepcopy(E[4027]).findall(W('tr')):
    tp.append(strip_marks(r))
OUT.append(tp)
n45, t45 = oldcap(4029)
OUT.append(cap('ns_nhansu', t45, old=n45))

# ---------- 3.7 ----------
OUT.append(mk('H2', '3.7 Phân bổ tài trợ và đối tác'))
OUT.append(P('Bên cạnh nguồn kinh phí trực tiếp, dự án huy động nguồn lực từ nhà trường, nhà tài trợ, đối tác chiến lược, '
             'đơn vị đồng hành và các đơn vị bảo trợ. Mỗi bên được phân bổ theo nhu cầu nguồn lực của từng hoạt động, với '
             'các hình thức hỗ trợ: kinh phí, cơ sở vật chất, chuyên môn, bối cảnh sản xuất và truyền thông.'))
OUT.append(P('Việc phân bổ đối tác theo từng hoạt động giúp giảm gánh nặng tài chính cho nhóm, đồng thời tăng tính chuyên môn '
             'và độ tin cậy của dự án, nhất là với giải đấu cần trọng tài có chứng nhận và sự công nhận của giới trong nghề.'))
TT = [
    ['Nhà trường\n(Trường Đại học FPT Hà Nội, Đoàn Thanh niên, Chương trình Phát triển Cá nhân)',
     'Phê duyệt; cơ sở vật chất (Omega Hub, sảnh Alpha, sảnh Delta, bàn ghế, khung backdrop); kinh phí hỗ trợ 49.500.000 '
     'đồng (sân khấu và kỹ thuật, giải thưởng, chi phí cán bộ, giảng viên hỗ trợ sự kiện)',
     'Giải “Thiên Linh Tranh Vũ”; booth “Tam Linh Kỳ Nguyện”'],
    ['Nhà tài trợ\n(Công ty Cổ phần DL Media Group, Trung tâm Ngoại ngữ BlueSky)',
     'Tài trợ cho giải; quyền lợi tài trợ và hình ảnh nhà tài trợ tại giải [CẦN BỔ SUNG: hình thức và giá trị tài trợ]',
     'Giải “Thiên Linh Tranh Vũ”'],
    ['Đối tác chuyên môn\n(FPTU Cóc Gia Đường Club, Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội)',
     'Đồng tổ chức và bảo trợ chuyên môn; sân tập và nhân vật vận động viên; kiểm duyệt nội dung chuyên môn; kênh '
     'truyền thông đăng song song',
     'Giải đấu; chuỗi “Tam Linh Khí Fact”; phim “Tam Linh Bách Luyện”; fanpage và TikTok'],
    ['Cố vấn chuyên môn và Hội đồng trọng tài',
     'Cố vấn chuyên môn; 15 trọng tài có chứng nhận trọng tài quốc gia chấm thi',
     'Giải đấu; nội dung chuyên môn trên các kênh'],
    ['Đơn vị đồng hành sản xuất\n(MPM Store)',
     'Xưởng chế tác và nhân vật nghệ nhân (hỗ trợ phi lợi nhuận)', 'Phim “Tam Linh Bách Luyện”'],
    ['Đơn vị bảo trợ truyền thông và hình ảnh',
     'Đăng bài, ghi hình và đưa tin; mỗi đơn vị bảo trợ truyền thông đăng 01 bài cho mỗi hoạt động chính (03 bài/đơn vị)',
     'Các hoạt động chính của chiến dịch'],
    ['Đại sứ truyền thông và CLB khách mời',
     'Lan tỏa thông tin giải; tiết mục biểu diễn (CLB nhạc cụ dân tộc FTIC, Blazie Dance Team)', 'Giải “Thiên Linh Tranh Vũ”'],
]
OUT.append(table(['NHÓM ĐỐI TÁC', 'HÌNH THỨC HỖ TRỢ', 'HOẠT ĐỘNG ĐƯỢC HỖ TRỢ'], TT, [4.6, 6.8, 4.5], size=10.5))
OUT.append(cap('tt1', 'Phân bổ nhà tài trợ và đối tác theo hoạt động'))
OUT.append(P('Danh sách cụ thể các đơn vị, cá nhân đồng hành cùng phạm vi và vai trò trong dự án được trình bày trong bảng dưới đây:'))
BT = ['Đoàn Lân Sư Rồng Nhơn Nghĩa Đường Việt Nam – TP. HCM', 'Đoàn Lân Sư Rồng Long Nghĩa Đường – Tỉnh Thái Nguyên',
      'Đoàn Lân Sư Rồng Tứ Câu – Thành phố Đà Nẵng', 'Đoàn Lân Sư Rồng Tứ Kỳ Hà Nội', 'Đoàn Lân Sư Rồng Hoàng Thư Đà Nẵng',
      'Đoàn Nghệ thuật Lân Sư Rồng Quang Châu Đường', 'Câu lạc bộ võ thuật Lân Sư Rồng Nhân Nghĩa Đường',
      'Trang thông tin điện tử tổng hợp Giải trí Văn Hóa', 'Youth+']
for k, nm in enumerate(BT):  # kiểm tra với mục 1.4.3
    assert any(txt(E[i]).strip().replace(' - ', ' – ') == nm for i in range(3272, 3281)), nm
DS = [
    ['Đối tác chiến lược', 'Trường Đại học FPT Hà Nội', 'Toàn dự án', 'Phê duyệt, cơ sở vật chất và kinh phí hỗ trợ giải đấu'],
    [None, 'FPTU Cóc Gia Đường Club', 'Toàn dự án', 'Đồng tổ chức giải; bảo trợ chuyên môn; kênh truyền thông đăng song song'],
    ['Nhà tài trợ', 'Công ty Cổ phần DL Media Group', 'Giải “Thiên Linh Tranh Vũ”', 'Nhà tài trợ Bạc'],
    [None, 'Trung tâm Ngoại ngữ BlueSky', 'Giải “Thiên Linh Tranh Vũ”', 'Nhà tài trợ Đồng hành'],
    ['Bảo trợ truyền thông', '\n'.join(BT), 'Các hoạt động chính', 'Đăng bài, đưa tin về dự án và giải đấu'],
    [None, 'CLB FU Photography', 'Giải “Thiên Linh Tranh Vũ”', 'Bảo trợ hình ảnh: ghi hình và đưa tin về giải'],
    ['Cố vấn chuyên môn', 'Cô Nguyễn Thị Phương Lan – Phó Chủ tịch Liên đoàn Lân Sư Rồng Việt Nam', 'Dự án và giải đấu',
     'Cố vấn chuyên môn'],
    [None, 'Thầy Trần Quân – Huấn luyện viên FPTU Cóc Gia Đường Club', 'Dự án và giải đấu',
     'Tham vấn chuyên môn cho nội dung và giải đấu; tiếp nhận vận hành fanpage sau dự án'],
    ['Đơn vị đồng hành sản xuất', 'MPM Store', 'Phim “Tam Linh Bách Luyện”', 'Xưởng chế tác và nhân vật nghệ nhân'],
    [None, 'Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội', 'Phim “Tam Linh Bách Luyện”; giải đấu',
     'Nhân vật vận động viên, sân tập và màn phục dựng biểu diễn; bảo trợ chuyên môn cho giải'],
]
OUT.append(table(['NHÓM', 'TÊN ĐƠN VỊ / CÁ NHÂN', 'PHẠM VI TRONG DỰ ÁN', 'VAI TRÒ VÀ TRÁCH NHIỆM'], DS,
                 [3.0, 5.3, 3.2, 4.4], merge_cols=(0,), size=10.5))
OUT.append(cap('tt2', 'Danh sách đơn vị, cá nhân đồng hành và vai trò trong dự án'))

# ---------- 3.8 ----------
OUT.append(mk('H2', '3.8 Quản lý rủi ro'))
OUT.append(from_par(4044, 'Rủi ro của dự án được quản lý theo bốn bước',
                    replace=[('Bảng dưới đây gom', 'Mục 3.8.6 gom'),
                             ('(Bảng 22, Bảng 24, Bảng 26, Bảng 32, Bảng 35 tại mục 3.4.3)', '(mục 3.8.1 – 3.8.5)')]))
OUT.append(mk('H3', '3.8.1 Kế hoạch quản lý rủi ro – Giải “Thiên Linh Tranh Vũ”'))
add(T(3925, 3927, 'rr_giai'))
OUT.append(mk('H3', '3.8.2 Kế hoạch quản lý rủi ro – Booth “Tam Linh Kỳ Nguyện” và truyền thông tại CLB'))
OUT.append(risk24)
OUT.append(cap('rr_ht', 'Quản lý rủi ro hoạt động hỗ trợ'))
OUT.append(mk('H3', '3.8.3 Kế hoạch quản lý rủi ro – Cuộc thi “Tam Linh Khắc Họa”'))
add(T(3965, 3967, 'rr_tlkh'))
OUT.append(mk('H3', '3.8.4 Kế hoạch quản lý rủi ro – Fanpage “Tam Linh Vũ Khúc”'))
add(T(3943, 3945, 'rr_fp'))
OUT.append(mk('H3', '3.8.5 Kế hoạch quản lý rủi ro – TikTok “Tam Linh Vũ Khúc”'))
add(T(3975, 3977, 'rr_tt'))
OUT.append(mk('H3', '3.8.6 Tổng hợp rủi ro chính và kết quả xử lý'))
add(T(4047, 4046, 'rr_th'))
OUT.append(from_par(4048, 'Hai rủi ro ngoài dự tính'))

# ---------- Kết luận ----------
for i in range(4050, 4058):
    if E[i].tag == W('p') and txt(E[i]).strip():
        OUT.append(C(i))

# ================= hậu kỳ văn bản =================
allp = lambda: [p for el in OUT for p in ([el] if el.tag == W('p') else list(el.iter(W('p'))))]

# 0) tham chiếu tới phần đã chuyển khỏi Chương III hoặc tới số bảng/mục cũ của Chương IV
FIX = [('theo bảng màu nhận diện (Bảng 15)', 'theo bảng màu nhận diện (mục 4.3.2)'),
       ('Tuân thủ bộ nhận diện (mục 3.3.4)', 'Tuân thủ bộ nhận diện (mục 4.3.2)'),
       ('các mốc đã diễn ra lấy từ lịch đăng bài tại mục 4.3.2', 'các mốc đã diễn ra lấy từ lịch đăng bài ở Chương IV'),
       ('Người phụ trách theo Bảng 50 (mục 4.2.1), phần', 'Người phụ trách theo bảng phân công nhân sự giải đấu ở Chương IV, phần'),
       ('(Bảng 73)', '(Chương IV)')]
for o, n in FIX:
    hit = 0
    for p in allp():
        for t in p.iter(W('t')):
            if t.text and o in t.text:
                t.text = t.text.replace(o, n); hit += 1
    assert hit, o

# 1) tham chiếu bảng cũ (Bảng 9 – 48 của Chương III cũ) -> khóa mới
REF = re.compile(r'\bBảng\s+(\d+)\b')
UNK = set()
for p in allp():
    if id(p) in CAPS:
        continue
    for t in p.iter(W('t')):
        if t.text and 'Bảng' in t.text:
            def f(m):
                n = int(m.group(1))
                if n in OLD:
                    return 'Bảng ⟦%s⟧' % OLD[n]
                UNK.add(m.group(0)); return m.group(0)
            t.text = REF.sub(f, t.text)
# 2) đánh số chú thích theo thứ tự xuất hiện, bắt đầu từ Bảng 9 như bản tổng
NUM, k = {}, 8
for p in allp():
    if id(p) in CAPS:
        k += 1; NUM[CAPS[id(p)]] = k
missing = set(KEYS) - set(NUM)
assert not missing, missing
TOK = re.compile(r'⟦(\w+)⟧')
for p in allp():
    for t in p.iter(W('t')):
        if t.text and '⟦' in t.text:
            t.text = TOK.sub(lambda m: str(NUM[m.group(1)]), t.text)

# 3) tên giải đầy đủ
FULLC = '“Thiên Linh Tranh Vũ” Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
FULLU = '“THIÊN LINH TRANH VŨ” GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026'
PROT = re.compile(r'(?:(?:[Gg]iải|GIẢI)(?: đấu)? )?(?:Lân Sư Rồng )?["“]?Thiên Linh Tranh Vũ["”]?\s*(?:[|–-]\s*)?Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng [Ll]ần thứ I [Nn]ăm 2026')
PROTU = re.compile(r'(?:GIẢI )?["“]?THIÊN LINH TRANH VŨ["”]?\s*(?:[|–-]\s*)?GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026')
CTA = '“Đăng ký tham gia THIÊN LINH TRANH VŨ”'


def name(s):
    s = s.replace(CTA, '\x04')
    s = PROT.sub('\x02', s); s = PROTU.sub('\x03', s)
    s = tengiai.apply(s)
    s = s.replace(tengiai.FULL, FULLC).replace(tengiai.FULL_UP, FULLU)
    return s.replace('\x02', FULLC).replace('\x03', FULLU).replace('\x04', CTA)


for p in allp():
    ts = [t for t in p.iter(W('t')) if t.text]
    # gộp chữ trong từng run để không bỏ sót tên bị tách run
    for t in ts:
        if 'Tranh Vũ' in t.text or 'TRANH VŨ' in t.text:
            t.text = name(t.text)
# tên bị tách giữa các run trong cùng đoạn
split_left = []
for p in allp():
    s = txt(p)
    if ('Tranh Vũ' in s or 'TRANH VŨ' in s) and name(s) != s:
        split_left.append(s[:90])

# 4) che thông tin liên hệ
EMAIL = re.compile(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+')
PHONE = re.compile(r'(?<!\d)(?:\+84|0)(?:[\s.]?\d){8,10}(?!\d)')
masked = 0
for p in allp():
    for t in p.iter(W('t')):
        if t.text:
            n0 = t.text
            t.text = PHONE.sub('[đã ẩn]', EMAIL.sub('[đã ẩn]', t.text))
            masked += n0 != t.text
for p in allp():
    s = txt(p)
    assert not EMAIL.search(s) and not PHONE.search(s), s[:80]

# ================= ghép vào thân tài liệu =================
sect = body.find(W('sectPr'))
for el in list(body.iterchildren()):
    if el is not sect:
        body.remove(el)
for el in OUT:
    sect.addprevious(el)
# bỏ ảnh, liên kết không còn được tham chiếu
xml = d.element.xml
used = set(re.findall(r'r:(?:id|embed|link)="(rId\d+)"', xml))
part = d.part
dropped = 0
for rid, rel in list(part.rels.items()):
    if rid not in used and (rel.reltype.endswith('/image') or rel.reltype.endswith('/hyperlink')):
        del part.rels[rid]; dropped += 1
d.save(out)
print('phần tử:', len(OUT), '| số bảng:', len(NUM), '| Bảng %d–%d' % (9, k))
print('tham chiếu ngoài chương (giữ nguyên):', sorted(UNK))
print('ô đã che thông tin liên hệ:', masked, '| quan hệ bỏ:', dropped)
print('đoạn có tên giải bị tách run, chưa đổi:', split_left)
