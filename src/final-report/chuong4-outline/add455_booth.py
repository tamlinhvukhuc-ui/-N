"""Chèn bảng "Chi phí triển khai booth “Tam Linh Kỳ Nguyện”" vào mục 4.5.5 của bản nháp Chương IV,
sau phần chi phí giải đấu, trước phần chi phí hai kênh trực tuyến. Bảng dựng cùng khung với bảng chi phí
phim tài liệu (Hạng mục | Mô tả chi tiết | Số lượng | Đơn giá | VAT | Thành tiền).
Số liệu: bảng tổng dự trù kinh phí dự án (mục booth 4.736.262 đồng), bảng dự trù hoạt động hỗ trợ
(7.871.262 đồng, gồm in cờ) và bảng tổng chi phí toàn dự án (cờ “Kỳ Nguyện” 3.135.000 đồng).
Sau khi chèn, các bảng phía sau được đánh số lại.

Dùng: python3 -I add455_booth.py nhap_chuong4.docx out.docx
"""
import sys, re, copy
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

src, out = sys.argv[1:3]
d = docx.Document(src)
body = d.element.body
E = list(body.iterchildren())
W = lambda t: qn('w:' + t)
XS = '{http://www.w3.org/XML/1998/namespace}space'


def txt(el):
    return ''.join(x.text or '' for x in el.iter(W('t')))


def find(pred, start=0):
    for i in range(start, len(E)):
        if pred(E[i]):
            return i
    raise SystemExit('không tìm thấy mốc')


i_455 = find(lambda e: e.tag == W('p') and txt(e).strip().startswith('4.5.5 Chi phí triển khai thực tế'))
i_online = find(lambda e: e.tag == W('p') and txt(e).strip().endswith('Chi phí vận hành hai kênh truyền thông trực tuyến'), i_455)
i_film = find(lambda e: e.tag == W('p') and txt(e).strip().endswith('Chi phí triển khai phim tài liệu “Tam Linh Bách Luyện”'), i_455)
assert 'Kỳ Nguyện' not in ''.join(txt(E[k]) for k in range(i_455, i_film) if E[k].tag == W('p')), 'đã có bảng booth?'
T_LBL = E[i_online]
T_TBL = E[i_film + 1]
T_CAP = E[i_film + 2]
T_P = E[i_online - 1]          # đoạn ghi chú sau bảng chi phí giải
assert T_TBL.tag == W('tbl') and txt(T_CAP).startswith('Bảng ') and T_P.tag == W('p')

FULL = '“Thiên Linh Tranh Vũ” Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'


def set_runs(p, parts):
    runs = p.findall(W('r'))
    withfont = [r for r in runs if r.find(W('rPr')) is not None and r.find(W('rPr')).find(W('rFonts')) is not None]
    base = (withfont or runs)[0]
    for r in runs:
        p.remove(r)
    for t, b in parts:
        r = copy.deepcopy(base)
        for x in list(r):
            if x.tag != W('rPr'):
                r.remove(x)
        rpr = r.find(W('rPr'))
        for tag in ('b', 'bCs'):
            e = rpr.find(W(tag))
            if e is not None:
                rpr.remove(e)
        if b:
            for tag in ('bCs', 'b'):
                e = OxmlElement('w:' + tag); e.set(W('val'), '1')
                rpr.find(W('rFonts')).addnext(e)
        te = OxmlElement('w:t'); te.text = t; te.set(XS, 'preserve')
        r.append(te); p.append(r)
    return p


rows = T_TBL.findall(W('tr'))
DATA = rows[1]
TOTAL = [r for r in rows if txt(r).startswith('Tổng chi phí')][0]


def mkrow(tpl, vals, bold=False):
    tr = copy.deepcopy(tpl)
    for tc, v in zip(tr.findall(W('tc')), vals):
        ps = tc.findall(W('p'))
        for p in ps[1:]:
            tc.remove(p)
        set_runs(ps[0], [(v, bold)])
    return tr


def vnd(n):
    return '{:,}'.format(n).replace(',', '.') + ' VNĐ'


ITEMS = [  # hạng mục, mô tả, số lượng, đơn giá (cùng cách ghi với bảng chi phí Khí Fact và phim)
    ('Chi phí địa điểm #1: Sảnh Alpha', 'Mặt bằng đặt booth ngày 26/10/2026 (nhà trường hỗ trợ)', 0, 0),
    ('Chi phí địa điểm #2: Sảnh Delta', 'Mặt bằng đặt booth ngày 27/10/2026 (nhà trường hỗ trợ)', 0, 0),
    ('Chi phí bàn ghế, khung backdrop', 'Bàn, ghế và khung backdrop tại booth (mượn từ cơ sở vật chất của nhà trường)', 0, 0),
    ('Chi phí in ấn ấn phẩm booth', 'Poster, standee và ấn phẩm truyền thông offline tại booth (gồm vận chuyển)', 1, 2746262),
    ('Chi phí vật dụng booth', 'Bình nước phục vụ booth', 1, 891000),
    ('Chi phí giấy note', 'Giấy note để người tham gia viết lời chúc (01 gói)', 1, 252000),
    ('Chi phí bút', 'Bút để người tham gia viết lời chúc (10 chiếc)', 10, 7000),
    ('Chi phí ghim', 'Ghim (10 hộp)', 10, 31200),
    ('Chi phí quà tặng', 'Bánh kẹo tặng người tham gia viết lời chúc', 1, 465000),
    ('Chi phí nhân sự trực booth', 'Thành viên nhóm và Ban Tổ chức trực booth, giới thiệu dự án và giải (nhóm tự thực hiện)', 0, 0),
    ('Chi phí in cờ “Tam Linh Kỳ Nguyện”', 'In cờ hai mặt: mặt trước in logo các đoàn, mặt sau in 500 lời chúc thu tại booth; trao cho 19 đoàn tại lễ khai mạc giải (22/11/2026)', 1, 3135000),
]

t = copy.deepcopy(T_TBL)
for r in t.findall(W('tr'))[1:]:
    t.remove(r)
total = 0
for h, m, q, g in ITEMS:
    total += q * g
    t.append(mkrow(DATA, [h, m, str(q), vnd(g), '0%', vnd(q * g)]))
assert total == 7871262, total
t.append(mkrow(TOTAL, ['Tổng chi phí triển khai booth: Tam Linh Kỳ Nguyện', '', '', '', '', vnd(total)]))

lbl = copy.deepcopy(T_LBL)
for tn in lbl.iter(W('t')):
    if tn.text and 'Chi phí vận hành hai kênh truyền thông trực tuyến' in tn.text:
        tn.text = tn.text.replace('Chi phí vận hành hai kênh truyền thông trực tuyến', 'Chi phí triển khai booth “Tam Linh Kỳ Nguyện”')
cap = copy.deepcopy(T_CAP)
ts = list(cap.iter(W('t'))); ts[0].text = 'Bảng 0. Chi phí triển khai booth “Tam Linh Kỳ Nguyện”'
for x in ts[1:]:
    x.text = ''
note = copy.deepcopy(T_P)
set_runs(note, [('Chi phí booth “Tam Linh Kỳ Nguyện” là 4.736.262 VNĐ; cộng thêm chi phí in cờ “Tam Linh Kỳ Nguyện” '
                 '(3.135.000 VNĐ), tổng chi phí của hoạt động là 7.871.262 VNĐ, khớp với dự trù kinh phí hoạt động hỗ trợ '
                 'ở Chương III. Mặt bằng, bàn ghế và khung backdrop do nhà trường hỗ trợ; nhân sự trực booth do nhóm và '
                 'Ban Tổ chức tự đảm nhận. Trong bảng tổng chi phí toàn dự án, hai khoản booth và in cờ được ghi thành hai '
                 'dòng riêng.', False)])

anchor = E[i_online - 1]
for el in reversed([lbl, t, cap, note]):
    anchor.addnext(el)

# ---- đánh số lại bảng ----
CAPRE = re.compile(r'^\s*Bảng\s+(\d+)\.')
paras = [p for el in body.iterchildren() for p in ([el] if el.tag == W('p') else list(el.iter(W('p'))))]
n = None; MAP = {}
for p in paras:
    m = CAPRE.match(txt(p))
    if not m:
        continue
    old = int(m.group(1))
    n = old if n is None else n + 1
    if old:
        MAP[old] = n
    for tn in p.iter(W('t')):
        if tn.text and re.search(r'Bảng\s+%d\.' % old, tn.text):
            tn.text = re.sub(r'Bảng\s+%d\.' % old, 'Bảng %d.' % n, tn.text, count=1); break
    p.set('capdone', '1')
REF = re.compile(r'\bBảng\s+(\d+)\b')
changed = []
for p in paras:
    if p.get('capdone'):
        del p.attrib['capdone']; continue
    for tn in p.iter(W('t')):
        if tn.text and REF.search(tn.text):
            new = REF.sub(lambda m: 'Bảng %d' % MAP.get(int(m.group(1)), int(m.group(1))), tn.text)
            if new != tn.text:
                changed.append((tn.text[:50], new[:50])); tn.text = new
d.save(out)
print('đổi số:', {k: v for k, v in MAP.items() if k != v}); print('tham chiếu đổi:', changed)
