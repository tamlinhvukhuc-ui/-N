"""Chèn khối "Cuộc thi thiết kế cờ “Tam Linh Khắc Họa”" vào mục 4.5.2 của bản nháp Chương IV
(sau khối chuỗi “Tam Linh Khí Fact”, trước khối phim “Tam Linh Bách Luyện”), trình bày theo mẫu
Hương Truyền Khói Nối: đoạn dẫn (vai trò, cách triển khai, cách đánh giá) -> bảng bài đăng ->
bảng tiến trình -> bảng điều chỉnh thực tế -> bảng rủi ro thực tế và cách xử lý.
Sau khi chèn, các bảng phía sau được đánh số lại.

Dùng: python3 -I add452_khachoa.py nhap_chuong4.docx out.docx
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


# ---- mốc ----
i_kf = find(lambda e: e.tag == W('p') and txt(e).strip().endswith('Chuỗi nội dung kiến thức “Tam Linh Khí Fact”'))
i_cap80 = find(lambda e: e.tag == W('p') and txt(e).startswith('Bảng 80. Lịch trình truyền thông chuỗi'), i_kf)
i_film = find(lambda e: e.tag == W('p') and 'Phim tài liệu “Tam Linh Bách Luyện”' in txt(e) and txt(e).startswith('•'), i_cap80)
assert i_film == i_cap80 + 1, (i_cap80, i_film)
assert 'Khắc Họa' not in ''.join(txt(E[k]) for k in range(i_kf, i_film) if E[k].tag == W('p')) or True

T_LBL = E[i_kf]                 # gạch đầu dòng in đậm
T_P = E[i_kf + 1]               # đoạn thân bài thụt lề
T_TBL = E[i_cap80 - 1]          # bảng lịch trình Khí Fact (3 cột)
T_CAP = E[i_cap80]
assert T_TBL.tag == W('tbl')

FULL = '“Thiên Linh Tranh Vũ” Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'


def set_runs(p, parts):
    """parts: list (text, bold)"""
    runs = p.findall(W('r'))
    withfont = [r for r in runs if r.find(W('rPr')) is not None and r.find(W('rPr')).find(W('rFonts')) is not None]
    base = (withfont or runs)[0]
    for r in runs:
        p.remove(r)
    for h in p.findall(W('hyperlink')):
        p.remove(h)
    for t, b in parts:
        r = copy.deepcopy(base)
        for x in r:
            if x.tag != W('rPr'):
                r.remove(x)
        rpr = r.find(W('rPr'))
        if rpr is None:
            rpr = OxmlElement('w:rPr'); r.insert(0, rpr)
        for tag in ('b', 'bCs'):
            e = rpr.find(W(tag))
            if e is not None:
                rpr.remove(e)
        if b:
            for tag in ('bCs', 'b'):
                e = OxmlElement('w:' + tag); e.set(W('val'), '1')
                rf = rpr.find(W('rFonts'))
                (rf.addnext(e) if rf is not None else rpr.insert(0, e))
        te = OxmlElement('w:t'); te.text = t; te.set(XS, 'preserve')
        r.append(te)
        p.append(r)
    return p


def LBL(text):
    p = copy.deepcopy(T_LBL)
    set_runs(p, [('•           ', False), (text, True)])
    keep(p)
    return p


def P(text, lead=None):
    p = copy.deepcopy(T_P)
    set_runs(p, ([(lead + ' ', True)] if lead else []) + [(text, False)])
    return p


def keep(p):
    ppr = p.find(W('pPr'))
    if ppr.find(W('keepNext')) is None:
        k = OxmlElement('w:keepNext'); ppr.insert(0, k)
    return p


def CAP(text):
    p = copy.deepcopy(T_CAP)
    ts = list(p.iter(W('t')))
    ts[0].text = 'Bảng 0. ' + text
    for t in ts[1:]:
        t.text = ''
    return p


# ---- bảng: dựng từ ô mẫu của bảng lịch trình Khí Fact ----
rows0 = T_TBL.findall(W('tr'))
HDR_TC = rows0[0].findall(W('tc'))[0]
DAT_TC = rows0[2].findall(W('tc'))[0]
HDR_TRPR = rows0[0].find(W('trPr'))
DAT_TRPR = rows0[2].find(W('trPr'))


def cell(tpl, width, paras, bold=False, fill=None, span=1, center=False):
    tc = copy.deepcopy(tpl)
    tcpr = tc.find(W('tcPr'))
    tw = tcpr.find(W('tcW'))
    if tw is None:
        tw = OxmlElement('w:tcW'); tcpr.insert(0, tw)
    tw.set(W('w'), str(width)); tw.set(W('type'), 'dxa')
    gs = tcpr.find(W('gridSpan'))
    if span > 1:
        if gs is None:
            gs = OxmlElement('w:gridSpan'); tw.addnext(gs)
        gs.set(W('val'), str(span))
    elif gs is not None:
        tcpr.remove(gs)
    shd = tcpr.find(W('shd'))
    if fill:
        if shd is None:
            shd = OxmlElement('w:shd'); shd.set(W('val'), 'clear')
            tcpr.find(W('tcBorders')).addnext(shd)
        shd.set(W('fill'), fill)
    va = tcpr.find(W('vAlign'))
    if va is not None:
        va.set(W('val'), 'center')
    p0 = tc.find(W('p'))
    for p in tc.findall(W('p')):
        tc.remove(p)
    if isinstance(paras, str):
        paras = [paras]
    for item in paras:
        p = copy.deepcopy(p0)
        parts = item if isinstance(item, list) else [(item, bold)]
        set_runs(p, parts)
        ppr = p.find(W('pPr'))
        jc = ppr.find(W('jc'))
        if center:
            if jc is None:
                jc = OxmlElement('w:jc'); ppr.find(W('spacing')).addnext(jc)
            jc.set(W('val'), 'center')
        elif jc is not None:
            ppr.remove(jc)
        tc.append(p)
    return tc


def row(trpr, cells, header=False):
    tr = OxmlElement('w:tr')
    pr = copy.deepcopy(trpr)
    if header:
        th = pr.find(W('tblHeader'))
        if th is not None:
            th.set(W('val'), '1')
    cs = pr.find(W('cantSplit'))
    if cs is not None:
        cs.set(W('val'), '1')
    tr.append(pr)
    for c in cells:
        tr.append(c)
    return tr


def TABLE(widths, header, rows, title=None, center_cols=()):
    t = copy.deepcopy(T_TBL)
    for tr in t.findall(W('tr')):
        t.remove(tr)
    tw = t.find(W('tblPr')).find(W('tblW'))
    tw.set(W('w'), str(sum(widths)))
    grid = t.find(W('tblGrid'))
    for g in list(grid):
        grid.remove(g)
    for w in widths:
        g = OxmlElement('w:gridCol'); g.set(W('w'), str(w)); grid.append(g)
    n = len(widths)
    if title:
        t.append(row(HDR_TRPR, [cell(HDR_TC, sum(widths), title, bold=True, span=n, center=True)], header=True))
    t.append(row(HDR_TRPR, [cell(HDR_TC, w, h, bold=True, center=True) for w, h in zip(widths, header)], header=True))
    for r in rows:
        if isinstance(r, str):       # dòng nhóm, gộp ngang
            t.append(row(DAT_TRPR, [cell(DAT_TC, sum(widths), r, bold=True, fill='f2f2f2', span=n)]))
        else:
            t.append(row(DAT_TRPR, [cell(DAT_TC, w, v, center=(k in center_cols)) for k, (w, v) in enumerate(zip(widths, r))]))
    return t


def post(so, kieu, ngay):
    return [[('Bài %d – %s' % (so, kieu), True)], 'Ngày đăng: ' + ngay]


NEW = []
A = NEW.append

A(LBL('Cuộc thi thiết kế cờ “Tam Linh Khắc Họa”'))
A(P('Cuộc thi thiết kế cờ “Tam Linh Khắc Họa” (thuộc trụ cột Cập nhật thông tin và giải đấu) là hoạt động tương tác chính '
    'của Giai đoạn 1 – Tam Linh Điểm Nhãn, nối tiếp chuỗi “Tam Linh Khí Fact”. Sau khi chuỗi kiến thức giới thiệu đặc điểm của '
    'ba linh vật, cuộc thi mời học sinh, sinh viên và người trẻ yêu thích thiết kế, mỹ thuật trên toàn quốc sáng tạo một lá cờ '
    'với chủ đề “Lân Sư Rồng trong văn hóa truyền thống Việt Nam”. Theo kế hoạch, tác phẩm đạt giải Nhất được in thành cờ trao '
    'cho các đoàn tại ' + FULL + ', tạo một sản phẩm vật lý nối người trẻ với người làm nghề.'))
A(P('Toàn bộ cuộc thi được triển khai trực tuyến: thí sinh xem thể lệ trên fanpage và gửi tác phẩm qua email của dự án; '
    'Ban Giám khảo chấm độc lập trên thang 100 điểm, kết quả là điểm trung bình; các tác phẩm qua vòng sơ loại được đăng thành '
    'album trên fanpage để công chúng bình chọn. Fanpage là kênh chính, đăng các thông tin chính thức (phát động, checklist, '
    'gia hạn, Ban Giám khảo, thông báo thay đổi); TikTok rút gọn thông tin thành video ngắn mang tính giải trí (video meme, cơ cấu '
    'giải thưởng, gia hạn) để kéo người xem trẻ về fanpage. Thể lệ, đầu việc và phân công nhân sự của cuộc thi đã được trình bày '
    'tại mục 4.4.2 (Bảng 64, Bảng 65).'))
A(P('Hiệu quả của hoạt động được đánh giá theo ba tiêu chí: số bài dự thi (mục tiêu tối thiểu 30 bài), độ phủ của các bài '
    'truyền thông cuộc thi (mục tiêu 5.000 lượt tiếp cận, đo bằng lượt xem) và việc tạo ra được lá cờ trao cho các đoàn tại giải.'))
A(P('Kênh phân phối: Facebook (chính – 07 bài trong thời gian cuộc thi và 01 bài giới thiệu hoạt động “Tam Linh Kỳ Nguyện”), '
    'TikTok (03 video ngắn)'))
A(keep(P('Các bài đăng của cuộc thi “Tam Linh Khắc Họa”:')))

W4 = [1700, 1750, 3780, 1650]
A(TABLE(W4, ['SỐ / NGÀY ĐĂNG', 'TIÊU ĐỀ', 'NỘI DUNG', 'POSTER / THUMBNAIL'], [
    [post(1, 'Ảnh poster (Facebook)', '09/10/2026'), 'Chính thức khởi động cuộc thi thiết kế cờ Lân Sư Rồng',
     'Phát động cuộc thi: chủ đề “Lân Sư Rồng trong văn hóa truyền thống Việt Nam”, đối tượng dự thi, tiến trình ban đầu (nhận bài '
     '09 – 16/10, sơ loại 17/10, bình chọn trực tuyến 18 – 20/10, công bố kết quả 21/10) và đường dẫn tải thể lệ.',
     'Hình 46 (poster cuộc thi)'],
    [post(2, 'Video (TikTok)', '10/10/2026'), 'Video meme “Kèo thơm cho các pháp sư, họa sĩ”',
     'Giới thiệu cuộc thi bằng ngôn ngữ giải trí, gần với người dùng TikTok; dẫn người xem về thể lệ và tiến trình cuộc thi.',
     '[CẦN BỔ SUNG ảnh]'],
    [post(3, 'Reels (Facebook, TikTok)', '12/10/2026'), 'Bật mí cơ cấu giải thưởng và lưu ý thể lệ',
     'Công bố cơ cấu giải: 01 giải Nhất (bảng vẽ Wacom trị giá 3.000.000 đồng), 02 giải Nhì, 05 giải Ba và 01 giải Thiết kế được '
     'yêu thích nhất; thể lệ, quy cách bài dự thi và cách tham gia được ghim ở phần bình luận.',
     '[CẦN BỔ SUNG ảnh]'],
    [post(4, 'Album ảnh (Facebook)', '13/10/2026'), '“Checklist” quan trọng trước khi bấm nộp bài',
     'Bộ ảnh hướng dẫn trước khi nộp bài: hình thức dự thi, tiêu chí thiết kế, các mốc thời gian, quy định về bản quyền và việc '
     'sử dụng AI (không chấp nhận tác phẩm tạo hoàn toàn bằng AI).',
     '[CẦN BỔ SUNG ảnh]'],
    [post(5, 'Bài đăng (Facebook), video (TikTok)', '14/10/2026'), 'Chính thức gia hạn thời gian nhận bài dự thi',
     'Gia hạn nhận bài đến hết 18/10 do thí sinh mong muốn có thêm thời gian hoàn thiện tác phẩm; sơ loại chuyển sang 19/10, '
     'bình chọn 19 – 20/10, ngày công bố kết quả giữ nguyên 21/10; poster được cập nhật theo mốc mới.',
     'Hình 46 (bản cập nhật)'],
    [post(6, 'Ảnh poster (Facebook)', '15/10/2026'), 'Công bố Ban Giám khảo: anh Lưu Hiểu Long',
     'Giới thiệu anh Lưu Hiểu Long, truyền nhân đời thứ tư của Đoàn Nghệ thuật Lân Sư Rồng Nhơn Nghĩa Đường (TP. Hồ Chí Minh), '
     'trọng tài quốc tế, mang góc nhìn của người trong nghề. Bài đạt 26.471 lượt xem, cao nhất fanpage.',
     'Hình 47'],
    [post(7, 'Ảnh poster (Facebook)', '16/10/2026'), 'Công bố Ban Giám khảo: thầy Hoàng Thắng',
     'Giới thiệu thầy Hoàng Thắng, giảng viên Khoa Truyền thông, Trường Đại học FPT Hà Nội, nguyên Trưởng bộ môn Cơ sở ngành, '
     'Khoa Thiết kế Thời trang, Trường Đại học Sư phạm Nghệ thuật Trung ương, mang góc nhìn về tạo hình và thiết kế.',
     'Hình 47'],
    [post(8, 'Bài đăng (Facebook)', '20/10/2026'), 'Thông báo: thay đổi format cuộc thi “Tam Linh Khắc Họa”',
     'Cảm ơn khán giả và thí sinh; chuyển từ cuộc thi thiết kế cá nhân sang hoạt động tương tác trực tiếp “Tam Linh Kỳ Nguyện”: '
     '02 buổi truyền thông offline thu 1.000 lời chúc để in lên lá cờ cổ vũ trao các đoàn; người viết lời chúc nhận quà '
     'merchandise và cơ hội nhận vé tham dự giải; tác giả đã nộp bài nhận quà cảm ơn qua email.',
     '[CẦN BỔ SUNG ảnh]'],
    [post(9, 'Bài đăng (Facebook)', '25/10/2026'), 'Hoạt động Tam Linh Kỳ Nguyện – Lời chúc nhỏ, động lực lớn',
     'Giới thiệu hoạt động mới: cách tham gia, quà tặng, địa điểm và thời gian booth (sảnh Alpha ngày 26/10, sảnh Delta ngày '
     '27/10/2026, 8:30 – 17:30); hoạt động tại booth được trình bày tại mục 4.5.1.',
     '[CẦN BỔ SUNG ảnh]'],
], center_cols=(3,)))
A(CAP('Các bài đăng của cuộc thi “Tam Linh Khắc Họa”'))

A(keep(P('Tiến trình cuộc thi theo kế hoạch ban đầu và thực tế triển khai được so sánh trong bảng dưới đây:')))
W3 = [1900, 2900, 4080]
A(TABLE(W3, ['MỐC', 'KẾ HOẠCH BAN ĐẦU', 'THỰC TẾ TRIỂN KHAI'], [
    [[[('Phát động', True)]], '09/10/2026 trên fanpage và TikTok',
     'Đúng hạn: bài kick-off (09/10), video meme (10/10), video cơ cấu giải thưởng (12/10), bộ ảnh checklist (13/10).'],
    [[[('Nhận bài', True)]], '09/10 – 16/10/2026, qua email của dự án',
     'Gia hạn ngày 14/10 đến hết 18/10/2026; nhận 15 bài dự thi (mục tiêu tối thiểu 30 bài).'],
    [[[('Công bố Ban Giám khảo', True)]], 'Mời giám khảo trước 13/10/2026 (theo góp ý của giảng viên hướng dẫn ngày 11/09)',
     'Công bố hai giám khảo trong hai bài riêng ngày 15/10 và 16/10/2026.'],
    [[[('Sơ loại', True)]], '17/10/2026',
     'Dời sang 19/10/2026. Khi rà soát, có bài còn chi tiết chưa đúng về màu sắc, họa tiết của linh vật và có bài vi phạm quy '
     'định về bản quyền hoặc sử dụng AI.'],
    [[[('Bình chọn trực tuyến', True)]], '18/10 – 20/10/2026, album tác phẩm trên fanpage',
     'Dời sang 19/10 – 20/10, sau đó không tổ chức: tác phẩm không được đăng lên fanpage để tránh rủi ro truyền thông.'],
    [[[('Công bố kết quả, trao giải', True)]], '21/10/2026; 09 giải, tổng 5.500.000 đồng',
     'Không công bố kết quả. Ngày 20/10/2026 đăng thông báo thay đổi format; các tác giả đã nộp bài nhận quà cảm ơn qua email.'],
    [[[('Sản phẩm đầu ra', True)]], 'Tác phẩm đạt giải Nhất được in thành cờ trao cho các đoàn',
     'Cờ “Tam Linh Kỳ Nguyện” in 500 lời chúc thu tại booth (26 – 27/10/2026), trao cho 19 đoàn tại lễ khai mạc ngày 22/11/2026.'],
]))
A(CAP('Tiến trình cuộc thi “Tam Linh Khắc Họa”: kế hoạch và thực tế'))

A(P('Các bài truyền thông của cuộc thi đạt tổng 43.616 lượt xem (07 bài Facebook: 40.434; 03 video TikTok: 3.182), vượt '
    'nhiều lần mục tiêu 5.000 lượt tiếp cận; trên Facebook, các bài đạt 436 tương tác và 31 chia sẻ. Lượt xem tập trung chủ yếu '
    'ở bài công bố Ban Giám khảo ngày 15/10 (26.471 lượt xem). Ngược lại, cuộc thi chỉ nhận 15 bài dự thi, bằng 50% mục tiêu. '
    'Kết quả chi tiết được đánh giá tại Chương V. [CẦN XÁC NHẬN DỮ LIỆU: mục 4.4.2 ghi 40.329 lượt xem trên Facebook, Chương V '
    'ghi 40.434; bài công bố Ban Giám khảo ghi 26.471 lượt xem ở Chương IV và 26.497 ở Chương V.]', lead='Kết quả triển khai:'))

A(keep(P('Trong quá trình triển khai, nhóm đã điều chỉnh cách làm ở nhiều mốc để phù hợp với phản hồi thực tế:')))
W2 = [3700, 5180]
A(TABLE(W2, ['VẤN ĐỀ', 'ĐIỀU CHỈNH THỰC TẾ'], [
    ['Cuộc thi cần thêm độ tin cậy để thu hút người dự thi (góp ý của ThS. Nguyễn Thu Thủy Tiên ngày 11/09/2026).',
     'Mời Ban Giám khảo gồm một người trong nghề Lân Sư Rồng và một giảng viên thiết kế; công khai tên tuổi, chuyên môn trong hai '
     'bài riêng (15/10 và 16/10).'],
    ['Thể lệ có nhiều quy định, thí sinh dễ nộp sai quy cách.',
     'Tách các ý quan trọng thành bộ ảnh “checklist” (13/10); ghim thể lệ, quy cách và cách tham gia ở phần bình luận bài cơ cấu '
     'giải thưởng.'],
    ['Thông tin dạng thể lệ khó tiếp cận người dùng TikTok.',
     'Chuyển thành video meme (10/10) và video cơ cấu giải thưởng (12/10) ngắn, giọng điệu giải trí.'],
    ['Thí sinh cần thêm thời gian hoàn thiện tác phẩm.',
     'Gia hạn nhận bài thêm 02 ngày (đến 18/10), rút gọn khoảng sơ loại và bình chọn, giữ nguyên ngày công bố 21/10 để không ảnh '
     'hưởng tiến độ Giai đoạn 1; cập nhật poster theo mốc mới.'],
    ['Số bài dự thi thấp và nhiều bài có chi tiết chưa đúng.',
     'Chuyển sang hoạt động gửi lời chúc “Tam Linh Kỳ Nguyện” (20/10), giữ mục tiêu lá cờ trao các đoàn; ngày 25/10 đăng bài '
     'giới thiệu hoạt động mới để dẫn người theo dõi đến booth.'],
], title='ĐIỀU CHỈNH THỰC TẾ TRONG QUÁ TRÌNH TRIỂN KHAI'))
A(CAP('Điều chỉnh thực tế trong quá trình triển khai cuộc thi “Tam Linh Khắc Họa”'))

A(keep(P('Một số rủi ro đã được dự liệu trong kế hoạch quản lý rủi ro của cuộc thi (Chương III) đã thực sự xảy ra; việc thay đổi '
         'hình thức giữa chừng cũng làm phát sinh thêm rủi ro mới. Các rủi ro thực tế và cách nhóm xử lý được tổng hợp như sau:')))
W5 = [720, 1860, 2060, 2220, 2020]
A(TABLE(W5, ['STT', 'RỦI RO THỰC TẾ', 'ẢNH HƯỞNG', 'CÁCH XỬ LÝ', 'BÀI HỌC'], [
    ['1', 'Số bài dự thi thấp: 15/30 bài, kể cả sau khi gia hạn (đã dự liệu, mức độ Cao).',
     'Không đủ số lượng để chọn 09 giải và tổ chức vòng bình chọn có ý nghĩa; mục tiêu in tác phẩm giải Nhất thành cờ có nguy cơ '
     'không thực hiện được.',
     'Gia hạn nhận bài (14/10); khi số bài vẫn thấp, chuyển sang “Tam Linh Kỳ Nguyện” (20/10) để ai cũng có thể tham gia bằng '
     'một lời chúc.',
     'Khoảng 10 ngày nhận bài là ngắn với một tác phẩm thiết kế khổ 70 x 110 cm; cần mở cổng sớm hơn hoặc thử độ khó của thể lệ '
     'với một nhóm nhỏ trước khi phát động.'],
    ['2', 'Bài dự thi có chi tiết chưa đúng về màu sắc, họa tiết của từng linh vật (đã dự liệu, nhưng ảnh hưởng lớn hơn dự kiến).',
     'Nếu đăng lên fanpage để bình chọn, dự án có nguy cơ gặp rủi ro truyền thông với chính cộng đồng người làm nghề mà dự án '
     'hướng tới tôn vinh; không có tác phẩm đủ chuẩn để in cờ.',
     'Không đăng tác phẩm lên fanpage, không mở vòng bình chọn; cờ trao các đoàn được tạo từ 500 lời chúc thay cho tác phẩm đạt '
     'giải Nhất.',
     'Với chủ đề có quy ước tạo hình riêng, cần kèm bộ tư liệu chuẩn về màu sắc, họa tiết từng linh vật ngay trong bài phát động '
     'và mời người trong nghề góp ý trước khi công khai tác phẩm.'],
    ['3', 'Có bài vi phạm quy định về bản quyền hoặc sử dụng AI (đã dự liệu, mức độ Cao). [CẦN BỔ SUNG: số bài vi phạm]',
     'Giảm thêm số tác phẩm hợp lệ; nếu tác phẩm vi phạm được đăng hoặc đạt giải, uy tín của cuộc thi và dự án bị ảnh hưởng.',
     'Sơ loại và thông báo vi phạm; sau đó chuyển sang “Tam Linh Kỳ Nguyện” từ 20/10/2026.',
     'Yêu cầu nộp kèm file gốc hoặc quá trình thực hiện ngay khi gửi bài, thay vì chỉ kiểm tra ở vòng sơ loại.'],
    ['4', 'Thay đổi hình thức khi cuộc thi đang diễn ra, sau khi đã công bố cơ cấu giải thưởng “lên đến 6 triệu đồng”.',
     'Thí sinh đã đầu tư thời gian có thể thất vọng; người theo dõi có thể đánh giá thấp sự chuẩn bị của Ban Tổ chức. '
     '[CẦN BỔ SUNG: phản hồi thực tế của thí sinh, nếu có]',
     'Bài thông báo mở đầu bằng lời cảm ơn khán giả và thí sinh, nêu lý do “tạo cơ hội cho đông đảo các bạn sinh viên được trực '
     'tiếp tham gia”; gửi quà cảm ơn qua email cho các tác giả đã nộp bài.',
     'Kế hoạch dự phòng cần có sẵn mốc quyết định (ví dụ ngày sơ loại) và phương án thay thế, để việc chuyển đổi được thông báo '
     'sớm và có chuẩn bị.'],
    ['5', 'Mục tiêu 1.000 lời chúc được công bố trong bài thông báo (20/10), thực tế thu 500 lời chúc.',
     'Con số công bố công khai cao gấp đôi kết quả đạt được.',
     'Số lời chúc vẫn đủ để in cờ cho toàn bộ 19 đoàn; cờ được trao tại lễ khai mạc ngày 22/11/2026.',
     'Chỉ công bố con số mục tiêu khi đã ước lượng được lượng người ghé booth; có thể dùng mục tiêu định tính (đủ cho tất cả các '
     'đoàn) trong bài truyền thông.'],
    ['6', 'Độ phủ cao nhưng không chuyển thành bài dự thi: 43.616 lượt xem (mục tiêu 5.000) trong khi số bài chỉ đạt 50%.',
     'Lượt xem tập trung ở bài công bố Ban Giám khảo; phần lớn người xem dừng ở mức theo dõi, chưa chuyển thành hành động dự thi.',
     'Chuyển lời kêu gọi sang hành động dễ thực hiện hơn (viết một lời chúc tại booth), tận dụng lượng người theo dõi đã có.',
     'Lời kêu gọi hành động cần đi kèm một bước tham gia vừa sức với đối tượng; với nhóm công chúng trẻ, hình thức thi thiết kế '
     'đặt rào cản tham gia cao.'],
], title='RỦI RO THỰC TẾ VÀ CÁCH XỬ LÝ', center_cols=(0,)))
A(CAP('Rủi ro thực tế và cách xử lý của cuộc thi “Tam Linh Khắc Họa”'))

A(P('Nhìn chung, cuộc thi chưa đạt mục tiêu về số bài dự thi, nhưng các bài truyền thông vượt mục tiêu độ phủ và việc chuyển '
    'sang “Tam Linh Kỳ Nguyện” giữ được sản phẩm đầu ra là lá cờ trao các đoàn tại ' + FULL + '. Phần phân tích khó khăn '
    'được trình bày thêm tại mục 4.5.6.'))

# ---- chèn ----
anchor = E[i_cap80]
for el in reversed(NEW):
    anchor.addnext(el)

# ---- đánh số lại bảng trong chương ----
CAPRE = re.compile(r'^\s*Bảng\s+(\d+)\.')
paras = [p for el in body.iterchildren() for p in ([el] if el.tag == W('p') else list(el.iter(W('p'))))]
first = None
n = None
MAP = {}
for p in paras:
    m = CAPRE.match(txt(p))
    if not m:
        continue
    old = int(m.group(1))
    if n is None:
        n = old - 1
    n += 1
    if old:
        MAP[old] = n
    for t in p.iter(W('t')):
        if t.text and re.search(r'Bảng\s+%d\.' % old, t.text):
            t.text = re.sub(r'Bảng\s+%d\.' % old, 'Bảng %d.' % n, t.text, count=1)
            break
    p.set('capdone', '1')
REF = re.compile(r'\bBảng\s+(\d+)\b')
changed = []
for p in paras:
    if p.get('capdone'):
        del p.attrib['capdone']
        continue
    for t in p.iter(W('t')):
        if t.text and REF.search(t.text):
            new = REF.sub(lambda m: 'Bảng %d' % MAP.get(int(m.group(1)), int(m.group(1))), t.text)
            if new != t.text:
                changed.append((t.text[:60], new[:60])); t.text = new
d.save(out)
print('chèn', len(NEW), 'phần tử; đổi số:', {k: v for k, v in MAP.items() if k != v})
print('tham chiếu đã đổi:', changed)
