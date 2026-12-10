"""Mục 3.1 Tổng quan kế hoạch tổng thể – dàn theo dạng bảng giai đoạn của bản mẫu.
Dữ liệu lấy từ mục 3.1, 2.2.4 (AIDA) và 3.4.2 của FINAL REPORT.
Dùng: python3 -I build31.py out.docx"""
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

T = '“Thiên Linh Tranh Vũ” Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'

PHASES = [
    'CHUẨN BỊ\n(Attention – Gieo tò mò)',
    'GIAI ĐOẠN 1: TAM LINH ĐIỂM NHÃN\n(Interest – Làm quen và tìm hiểu)',
    'GIAI ĐOẠN 2: TAM LINH BÁCH LUYỆN\n(Desire – Thấu hiểu và kết nối)',
    'GIAI ĐOẠN 3: TAM LINH HIỂN HÁCH\n(Action – Cổ vũ và tôn vinh)',
]
ROWS = [
    ('Thời gian', [
        'Tháng 8 – cuối tháng 9/2026',
        '01/10 – 27/10/2026',
        '28/10 – 06/11/2026',
        '07/11 – 12/12/2026',
    ]),
    ('Mục đích', [
        'Hoàn thiện nền tảng dự án và gieo sự tò mò ban đầu.',
        'Ra mắt dự án, xây dựng hệ thống kênh truyền thông sở hữu và cung cấp kiến thức nền tảng, giúp công chúng hiểu đúng hơn về Lân Sư Rồng như một bộ môn nghệ thuật – thể thao.',
        'Chuyển từ sự quan tâm sang thấu hiểu, tạo kết nối cảm xúc giữa công chúng và người làm nghề.',
        'Tôn vinh người làm nghề bằng một sân chơi thi đấu chuyên nghiệp trong môi trường đại học; tổng kết, đánh giá và lưu trữ các nội dung có giá trị lâu dài.',
    ]),
    ('Hoạt động chính', [
        'Hoàn thiện hồ sơ dự án, hồ sơ tài trợ và bộ nhận diện; mời đơn vị đồng hành, cố vấn chuyên môn, bảo trợ chuyên môn và bảo trợ truyền thông; chuỗi bài hint và bài coming soon.',
        'Kick-off dự án; giới thiệu đại sứ truyền thông và các đơn vị bảo trợ; chuỗi video “Tam Linh Khí Fact”; cuộc thi thiết kế cờ “Tam Linh Khắc Họa”, sau điều chỉnh thành booth gửi lời chúc “Tam Linh Kỳ Nguyện” tại sảnh Alpha và Delta.',
        'Ra mắt teaser, poster, trailer và chuỗi bài đếm ngược; công chiếu phim tài liệu “Tam Linh Bách Luyện”; chuỗi video ngắn trích từ phim.',
        f'Tổ chức {T} tại Omega Hub (21 – 22/11/2026); chuỗi bài tri ân các đoàn, trọng tài, nhà tài trợ và Ban Tổ chức; tổng kết dự án và bàn giao fanpage cho đơn vị đồng hành.',
    ]),
    ('Nội dung truyền thông', [
        'Hình ảnh hậu trường cận cảnh buổi tập, mặt trống, đầu lân (chưa công bố dự án); tên gọi và key visual của dự án.',
        'Thông điệp “Chạm Tam Linh, Vinh Tâm Sức”; kiến thức nền về bộ môn như nghi thức Khai quang Điểm nhãn, bộ nhạc cụ trống – xã – lố, đầu sư tử cổ truyền miền Bắc; lời chúc gửi các đoàn.',
        'Hành trình khổ luyện của vận động viên, huấn luyện viên và công việc tỉ mỉ của nghệ nhân chế tác; câu chuyện hậu trường về chấn thương, những buổi tập sớm và những chiếc đầu lân làm thủ công.',
        'Giới thiệu các đoàn và Hội đồng trọng tài; live update ngày thi đấu; nghi thức trao cờ “Tam Linh Kỳ Nguyện”; nội dung theo thời điểm (20/11 tôn vinh “người truyền lửa”, 24/11 Ngày Văn hóa Việt Nam); tri ân và tổng kết.',
    ]),
    ('Hình thức và kênh truyền thông', [
        'Facebook, TikTok.',
        'Facebook, TikTok; booth trực tiếp tại sảnh Alpha và Delta; kênh của các đơn vị bảo trợ truyền thông.',
        'Facebook (bản công chiếu đầy đủ), TikTok (teaser, trailer, trích đoạn).',
        'Sự kiện trực tiếp tại Omega Hub; Facebook, TikTok; kênh FPTU Cóc Gia Đường Club, các đơn vị bảo trợ truyền thông và kênh của nhà trường.',
    ]),
]

INTRO = ('Chiến dịch “Tam Linh Vũ Khúc” được triển khai từ tháng 8 đến ngày 12/12/2026, gồm bốn giai đoạn nối tiếp nhau: '
         'giai đoạn Chuẩn bị và ba giai đoạn truyền thông chính thức Tam Linh Điểm Nhãn, Tam Linh Bách Luyện, Tam Linh Hiển Hách. '
         'Các giai đoạn bám theo hành trình mà dự án muốn dẫn dắt công chúng: từ làm quen với bộ môn, đến thấu hiểu người làm nghề, '
         'và cuối cùng là cùng tôn vinh họ trên sàn đấu. Mỗi giai đoạn giữ một vai trò riêng, từ chuẩn bị nền tảng và gieo sự tò mò, '
         'cung cấp kiến thức, tạo kết nối cảm xúc, đến mời công chúng trực tiếp đến cổ vũ tại giải đấu.')
CAPTION = 'Bảng 14. Tổng quan kế hoạch tổng thể chiến dịch “Tam Linh Vũ Khúc”'
OUTRO = ('Qua bốn giai đoạn, chiến dịch được thiết kế theo hành trình “Tò mò → Tìm hiểu → Thấu hiểu → Cổ vũ”, tương ứng với mô hình AIDA '
         '(mục 2.2.4). Kết quả và phản hồi của giai đoạn trước là nền tảng cho giai đoạn sau, giúp thông điệp “Chạm Tam Linh, Vinh Tâm Sức” '
         'được duy trì nhất quán: công chúng được làm quen với bộ môn, hiểu hơn về những người đứng sau mỗi màn trình diễn, '
         'rồi trực tiếp đến sân đấu cổ vũ và gửi lời ghi nhận đến người làm nghề.')

RED, GOLD_LIGHT = '711717', 'F6EBD0'


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement('w:shd'); sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), fill)
    tcPr.append(sh)


def fmt_run(r, size=12, bold=False, italic=False, color=None):
    r.font.name = 'Times New Roman'; r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    r.font.size = Pt(size); r.bold = bold; r.italic = italic
    if color: r.font.color.rgb = RGBColor.from_string(color)


def body_par(d, text):
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format; pf.line_spacing = 2.0; pf.space_after = Pt(0)
    fmt_run(p.add_run(text))
    return p


d = Document()
sec = d.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
for m in ('left_margin', 'right_margin', 'top_margin', 'bottom_margin'):
    setattr(sec, m, Cm(2.54))

h = d.add_heading('', level=2)
fmt_run(h.add_run('3.1 Tổng quan kế hoạch tổng thể'), size=14, bold=True, color='000000')
body_par(d, INTRO)

tb = d.add_table(rows=1 + len(ROWS), cols=5)
tb.style = 'Table Grid'; tb.alignment = WD_TABLE_ALIGNMENT.CENTER
widths = [Cm(2.4)] + [Cm(3.4)] * 4
tb.autofit = False
hdr = ['GIAI ĐOẠN'] + PHASES
for j, t in enumerate(hdr):
    c = tb.rows[0].cells[j]; shade(c, RED)
    c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt_run(p.add_run(t), size=10.5, bold=True, color='FFFFFF')
for i, (label, vals) in enumerate(ROWS, start=1):
    c = tb.rows[i].cells[0]; shade(c, GOLD_LIGHT)
    c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt_run(p.add_run(label), size=10.5, bold=True)
    for j, v in enumerate(vals, start=1):
        c = tb.rows[i].cells[j]
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt_run(p.add_run(v), size=10.5)
for row in tb.rows:
    for j, c in enumerate(row.cells):
        c.width = widths[j]
    trp = row._tr.get_or_add_trPr(); cs = OxmlElement('w:cantSplit'); cs.set(qn('w:val'), 'true'); trp.append(cs)
tblPr = tb._tbl.tblPr
lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
tw = tblPr.find(qn('w:tblW'))
if tw is None:
    tw = OxmlElement('w:tblW'); tblPr.append(tw)
tw.set(qn('w:type'), 'dxa'); tw.set(qn('w:w'), str(int(sum(w.cm for w in widths) * 567)))
for gc, w in zip(tb._tbl.tblGrid.findall(qn('w:gridCol')), widths):
    gc.set(qn('w:w'), str(int(w.cm * 567)))
# lặp lại hàng tiêu đề khi bảng sang trang
trPr = tb.rows[0]._tr.get_or_add_trPr(); th = OxmlElement('w:tblHeader'); th.set(qn('w:val'), 'true'); trPr.append(th)

cp = d.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fmt_run(cp.add_run(CAPTION), italic=True)
body_par(d, OUTRO)
d.save(sys.argv[1])
