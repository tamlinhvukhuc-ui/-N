"""Dàn lại Chương IV theo outline Chương IV của bản mẫu (Hương Truyền Khói Nối).
Nguồn: bản export docx của Google Doc FINAL REPORT, thẻ TỔNG (TIẾNG VIỆT).
Dùng: python3 -I build4.py fr.docx out.docx tengiai_dir"""
import sys, re, copy
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

src, out, tgdir = sys.argv[1:4]
sys.path.insert(0, tgdir)
import tengiai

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


# ---- định vị các mốc trong thẻ TỔNG (TIẾNG VIỆT) ----
c3 = find_par(3600, len(E), 'CHƯƠNG III. PHÁT TRIỂN')
c4 = find_par(c3, len(E), 'CHƯƠNG IV. SẢN XUẤT')
c5 = find_par(c4, len(E), 'CHƯƠNG V. ĐÁNH GIÁ')
c1 = find_par(3100, c3, 'CHƯƠNG I. GIỚI THIỆU')
assert (c1, c3, c4, c5) == (3187, 3685, 4078, 4470), (c1, c3, c4, c5)

TPL = {'H1': E[4078], 'H2': E[4081], 'H3': E[4095], 'P': E[4097], 'B': E[4086], 'CAP': E[4100]}


def strip_marks(el):
    for tag in ('bookmarkStart', 'bookmarkEnd'):
        for b in list(el.iter(W(tag))):
            b.getparent().remove(b)
    return el


ORIGIN = {}


def C(i):
    """bản sao một phần tử nguồn"""
    el = strip_marks(copy.deepcopy(E[i]))
    ORIGIN[id(el)] = i
    return el


def R(a, b, skip=()):
    return [C(i) for i in range(a, b + 1)
            if i not in skip and E[i].tag not in (W('bookmarkStart'), W('bookmarkEnd'))]


def mk(kind, text, lead=None):
    el = strip_marks(copy.deepcopy(TPL[kind]))
    runs = [r for r in el.findall(W('r'))]
    for r in runs[1:]:
        el.remove(r)
    for h in el.findall(W('hyperlink')):
        el.remove(h)
    r0 = runs[0]
    if kind == 'B':
        r0.find(W('t')).text = '•           '
        if lead:
            rb = copy.deepcopy(r0)
            rpr = rb.find(W('rPr'))
            for t in ('b', 'bCs'):
                if rpr.find(W(t)) is None:
                    x = OxmlElement('w:' + t); x.set(W('val'), '1')
                    rpr.insert(1, x)
            rb.find(W('t')).text = lead
            el.append(rb)
        if text:
            rn = copy.deepcopy(r0)
            rn.find(W('t')).text = (' ' if lead else '') + text
            el.append(rn)
    else:
        r0.find(W('t')).text = text
        r0.find(W('t')).set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return el


def H4B(i, label=None):
    """đề mục cấp 4 -> gạch đầu dòng in đậm"""
    return mk('B', None, label or txt(E[i]).strip())


def indent(el, left=720):
    ppr = el.find(W('pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr'); el.insert(0, ppr)
    ind = ppr.find(W('ind'))
    if ind is None:
        ind = OxmlElement('w:ind')
        # đặt sau spacing nếu có
        sp = ppr.find(W('spacing'))
        (sp.addnext(ind) if sp is not None else ppr.insert(0, ind))
    ind.set(W('left'), str(left))
    return el


def sub(els):
    """thụt lề các phần tử nằm dưới một gạch đầu dòng chuyển từ đề mục cấp 4"""
    for el in els:
        if el.tag == W('p'):
            indent(el)
    return els


def replace_text(el, old, new):
    done = False
    for t in el.iter(W('t')):
        if t.text and old in t.text:
            t.text = t.text.replace(old, new); done = True
    if not done:
        raise SystemExit('Không thay được: ' + old[:60])
    return el


def set_text(el, new):
    ts = list(el.iter(W('t')))
    ts[0].text = new
    for t in ts[1:]:
        t.text = ''
    return el


def cap(text):
    return mk('CAP', 'Bảng 0. ' + text)


OUT = []
A = OUT.extend
a = OUT.append

# ================= CHƯƠNG IV =================
a(C(4078))
a(C(4079))

# ---------- 4.1 ----------
a(mk('H2', '4.1 Tổng quan kế hoạch triển khai'))
a(mk('P', 'Chương này trình bày quá trình sản xuất và triển khai các hoạt động đã được lập kế hoạch tại Chương III. Các hoạt động được chia thành hai nhóm chính là hoạt động truyền thông offline và hoạt động truyền thông online, cùng các hoạt động truyền thông khác (UGC, WOM, người có ảnh hưởng và Earned Media) hỗ trợ lan tỏa cho hai nhóm trên.'))
a(mk('H3', '4.1.1 Hoạt động truyền thông offline'))
a(mk('P', 'Các hoạt động offline tạo điểm chạm trực tiếp giữa dự án với sinh viên, giảng viên và cộng đồng Lân Sư Rồng, đồng thời là nguồn ảnh, video và UGC cho các kênh online:'))
a(mk('B', 'ngày 21 – 22/11/2026 tại Omega Hub, Trường Đại học FPT Hà Nội; 19 đoàn Lân Sư Rồng tranh tài ở hai nội dung Lân Địa Bửu và Rồng truyền thống.', 'Thiên Linh Tranh Vũ:'))
a(mk('B', 'ngày 26/10/2026 tại sảnh Alpha và 27/10/2026 tại sảnh Delta; thu lời chúc của sinh viên, giảng viên để in lên cờ cổ vũ trao cho các đoàn tại giải.', 'Booth “Tam Linh Kỳ Nguyện”:'))
a(mk('B', 'ngày 09 – 10/11/2026; giới thiệu giải trong ít phút đầu giờ học và kêu gọi sinh viên đến xem, đăng ký hỗ trợ Ban Tổ chức.', 'Truyền thông đầu giờ tại các lớp Vovinam:'))
a(mk('B', 'backdrop sân khấu, backdrop check-in, màn LED và màn TV, cờ, cúp, huy chương, certificate, bảng tên đội và thẻ tên tại sân đấu.', 'Ấn phẩm và màn hình tại sân đấu:'))
a(mk('H3', '4.1.2 Hoạt động truyền thông online'))
a(mk('P', 'Hai kênh online chính của dự án là fanpage Facebook và kênh TikTok “Tam Linh Vũ Khúc”, được phân vai như sau:'))
a(mk('B', 'kênh chính, đăng thông tin chính thức, bài kiến thức, câu chuyện người làm nghề, phim tài liệu và live update giải đấu.', 'Fanpage Facebook:'))
a(mk('B', 'kênh vệ tinh, rút gọn nội dung thành video dọc ngắn để tiếp cận người xem ngoài cộng đồng Lân Sư Rồng sẵn có.', 'TikTok:'))
a(mk('B', 'phim tài liệu “Tam Linh Bách Luyện” (Giai đoạn 2), chuỗi video kiến thức “Tam Linh Khí Fact” và cuộc thi “Tam Linh Khắc Họa” (sau chuyển thành hoạt động “Tam Linh Kỳ Nguyện”, Giai đoạn 1).', 'Sản phẩm nội dung trọng tâm:'))

# ---------- 4.2 ----------
a(mk('H2', '4.2 Phạm vi triển khai thực tế'))
a(mk('H3', '4.2.1 Phạm vi triển khai'))
a(mk('B', None, 'Phạm vi thời gian'))
a(indent(mk('P', 'Dự án được triển khai trong khoảng thời gian từ tháng 8 đến tháng 12/2026, trong đó giai đoạn truyền thông chính thức diễn ra từ ngày 01/10 đến ngày 12/12/2026, gồm ba giai đoạn: Giai đoạn 1 (01/10 – 27/10/2026), Giai đoạn 2 (28/10 – 06/11/2026) và Giai đoạn 3 (07/11 – 12/12/2026).')))
a(mk('B', None, 'Phạm vi không gian'))
a(indent(mk('P', 'Không gian hoạt động tập trung chủ yếu tại Trường Đại học FPT Hà Nội, nơi có đông đảo sinh viên và FCOC - FPTU Cóc Gia Đường Club đang hoạt động, đồng thời mở rộng đến các đoàn Lân Sư Rồng tại Hà Nội và các tỉnh phía Bắc. Các địa điểm triển khai thực tế gồm sảnh Alpha, sảnh Delta, các lớp Vovinam và tòa Omega Hub trong khuôn viên trường, cùng sân tập của Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội (buổi quay phim tài liệu).')))
a(mk('B', None, 'Phạm vi đối tượng'))
a(indent(C(3313 if False else 0) if False else mk('P', 'Đối tượng chính của dự án là cộng đồng Lân Sư Rồng, bao gồm vận động viên, huấn luyện viên, nghệ nhân chế tác và các đoàn, CLB. Đối tượng thứ cấp là người hâm mộ và giới trẻ Gen Z – Gen Alpha, nhóm yêu thích các nội dung giải trí nhanh, cởi mở với trải nghiệm văn hóa nhưng chưa có nhiều hiểu biết về bộ môn.')))
a(mk('B', None, 'Phạm vi kênh truyền thông online'))
a(indent(mk('P', 'Các kênh truyền thông trực tuyến chính bao gồm Fanpage và TikTok Tam Linh Vũ Khúc, fanpage FPTU Cóc Gia Đường Club (FCOC), cùng với các kênh của đơn vị bảo trợ truyền thông và kênh chính thức của nhà trường.')))
a(mk('B', None, 'Phạm vi nội dung online'))
a(indent(mk('P', 'Nội dung trên các kênh được xây dựng theo các trụ cột nội dung (content pillar) tại mục 3.3.3 và triển khai qua các sản phẩm chính: chuỗi “Tam Linh Khí Fact”, phim tài liệu “Tam Linh Bách Luyện”, cuộc thi “Tam Linh Khắc Họa” – hoạt động “Tam Linh Kỳ Nguyện”, các bài truyền thông cho Thiên Linh Tranh Vũ và nội dung do người dùng tạo.')))

a(mk('H3', '4.2.2 Tiến độ triển khai thực tế'))
a(C(4082)); a(cap('Tiến độ triển khai thực tế các hoạt động của dự án'))
a(C(4083))

a(mk('H3', '4.2.3 Tài liệu triển khai và phụ lục'))
a(mk('P', 'Do khối lượng tài liệu triển khai lớn, thân bài chỉ trình bày phần tóm tắt (danh sách đầu việc, phân công nhân sự, agenda và lịch đăng bài); bản đầy đủ của từng tài liệu được đính kèm ở phụ lục như sau:'))
A(R(4086, 4093, skip={4088}))

# ---------- 4.3 ----------
a(mk('H2', '4.3 Bộ nhận diện dự án'))
a(mk('H3', '4.3.1 Concept'))
a(mk('B', None, 'Tên dự án'))
A(sub([C(3211), C(3212)]))
a(mk('B', None, 'Ý tưởng lớn (Big Idea)'))
A(sub([C(3771)]))
a(mk('B', None, 'Thông điệp chủ đạo (Key Message)'))
A(sub([C(3221), C(3222), C(3223), C(3224), C(3225)]))
a(mk('B', None, 'Định vị (Brand Positioning)'))
a(indent(mk('P', '[CẦN BỔ SUNG] Câu định vị của dự án chưa có trong FINAL REPORT (mục 2.4.1 mới nêu lý thuyết STP).')))
a(mk('B', None, 'Giọng điệu (Tone & Mood)'))
A(sub([C(3783), C(3784), C(3785)]))

a(mk('H3', '4.3.2 Key Visual'))
# 3.3.4 phần thiết kế (3809–3868); đề mục cấp 4 -> gạch đầu dòng đậm
kv = []
heads = {3809, 3811, 3817, 3825, 3834, 3848, 3865}
i = 3809
block = []
for i in range(3809, 3869):
    if i in heads:
        kv.append(H4B(i))
    elif E[i].tag not in (W('bookmarkStart'), W('bookmarkEnd')):
        kv.append(C(i))
A(kv)

a(mk('H3', '4.3.3 Ứng dụng bộ nhận diện'))
a(mk('P', 'Bộ nhận diện được áp dụng thống nhất trên các ấn phẩm offline của dự án và của giải đấu, gồm:'))
a(mk('B', None, 'Ấn phẩm và màn hình tại sân đấu'))
el = C(4129)
replace_text(el, '•           Ấn phẩm và màn hình tại sân đấu (Out-of-Home Communication) ', '')
a(indent(el))
A(R(4130, 4162))
a(mk('B', None, 'Cờ “Tam Linh Kỳ Nguyện”'))
a(indent(mk('P', 'Cờ được in hai mặt: mặt trước in logo các đoàn tham gia giải, mặt sau in lời chúc thu thập tại booth “Tam Linh Kỳ Nguyện”.')))
A(R(4117, 4122))
a(mk('B', None, 'Ấn phẩm tại booth'))
el = C(4359); a(indent(el))
a(mk('B', None, 'Áo, thẻ và dây thẻ Ban Tổ chức'))
a(indent(mk('P', '[CẦN BỔ SUNG] Hình ảnh và mô tả thiết kế áo, thẻ và dây thẻ Ban Tổ chức, trọng tài (đã có trong bảng chi phí tại mục 4.5.5 nhưng chưa có ảnh).')))

# ---------- 4.4 ----------
a(mk('H2', '4.4 Tiền sản xuất'))
a(mk('P', 'Mục này trình bày quy trình chuẩn bị cho từng hoạt động theo các chiến thuật truyền thông đã xây dựng ở Chương III, gồm danh sách đầu việc, phân công nhân sự và kế hoạch nội dung; bản đầy đủ của các tài liệu được liệt kê tại mục 4.2.3.'))
a(mk('H3', '4.4.1 Tiền sản xuất hoạt động truyền thông offline'))
a(H4B(4096, 'Thiên Linh Tranh Vũ'))
A(sub(R(4097, 4107)))
a(mk('B', None, 'Truyền thông đầu giờ tại các lớp Vovinam (Class-based Communication)'))
el = C(4109); replace_text(el, '•           Truyền thông đầu giờ tại các lớp Vovinam trong trường (Class-based Communication) ', ''); a(indent(el))
A(R(4110, 4115))
a(mk('B', None, 'Booth Tam Linh Kỳ Nguyện (Event-Based Communication)'))
el = C(4116); replace_text(el, '•           Booth Tam Linh Kỳ Nguyện (Event-Based Communication) ', ''); a(indent(el))
a(indent(mk('P', 'Thiết kế cờ “Tam Linh Kỳ Nguyện” được trình bày tại mục 4.3.3 (Hình 19 và Hình 20).')))
A(R(4123, 4128))
a(mk('B', None, 'Ấn phẩm và màn hình tại sân đấu (Out-of-Home Communication)'))
a(indent(mk('P', 'Các đầu việc thiết kế, in ấn và phân công nhân sự cho ấn phẩm tại sân đấu được trình bày trong Bảng 56 và Bảng 57; hình ảnh các ấn phẩm được trình bày tại mục 4.3.3.')))
A(R(4163, 4168))

a(mk('H3', '4.4.2 Tiền sản xuất hoạt động truyền thông online'))
a(C(4171))
for h, s, e in [(4172, 4173, 4179), (4180, 4181, 4209), (4210, 4211, 4232), (4233, 4234, 4244), (4245, 4246, 4258)]:
    a(H4B(h)); A(sub(R(s, e)))

a(mk('H3', '4.4.3 Tiền sản xuất các hoạt động truyền thông khác'))
for h, s, e in [(4261, 4262, 4270), (4271, 4272, 4279), (4280, 4281, 4288), (4289, 4290, 4296), (4297, 4298, 4298)]:
    a(H4B(h)); A(sub(R(s, e)))

# ---------- 4.5 ----------
a(mk('H2', '4.5 Triển khai dự án'))
a(mk('H3', '4.5.1 Triển khai hoạt động truyền thông offline'))
a(H4B(4303, 'Thiên Linh Tranh Vũ'))
blk = R(4304, 4347)
A(sub(blk))
A(sub(R(4352, 4355)))
a(H4B(4356, 'Các hoạt động truyền thông bổ trợ'))
A(sub(R(4357, 4364, skip={4359})))

a(mk('H3', '4.5.2 Triển khai hoạt động truyền thông online'))
a(H4B(4367)); A(sub([C(4368), C(4369)])); a(cap('Số lượng nội dung theo content pillar trên fanpage Facebook (kế hoạch và thực tế)'))
a(H4B(4370)); A(sub([C(4371), C(4372)])); a(cap('Số lượng nội dung theo content pillar trên kênh TikTok (kế hoạch và thực tế)'))
a(H4B(4375)); A(sub(R(4376, 4381)))
a(cap('Lịch trình truyền thông chuỗi “Tam Linh Khí Fact”'))
a(H4B(4384)); A(sub(R(4385, 4389)))
a(cap('Lịch trình truyền thông phim tài liệu “Tam Linh Bách Luyện”'))

a(mk('H3', '4.5.3 Triển khai các hoạt động truyền thông khác'))
a(H4B(4394)); A(sub(R(4395, 4408, skip={4404})))
a(H4B(4409)); A(sub(R(4410, 4415)))
a(H4B(4416)); A(sub(R(4417, 4422)))

a(mk('H3', '4.5.4 Tổng kết thành tích và dấu ấn nổi bật'))
a(C(4425)); a(cap('Tổng kết thành tích và dấu ấn nổi bật theo kênh, hoạt động'))

a(mk('H3', '4.5.5 Chi phí triển khai thực tế'))
a(C(4428))
a(mk('B', None, 'Chi phí tổ chức Thiên Linh Tranh Vũ'))
a(C(4349)); a(cap('Chi phí tổ chức Thiên Linh Tranh Vũ'))
a(indent(C(4351)))
a(mk('B', None, 'Chi phí vận hành hai kênh truyền thông trực tuyến'))
a(C(4374)); a(cap('Chi phí vận hành hai kênh truyền thông trực tuyến'))
a(mk('B', None, 'Chi phí triển khai chuỗi nội dung kiến thức “Tam Linh Khí Fact”'))
a(C(4383)); a(cap('Chi phí triển khai chuỗi “Tam Linh Khí Fact”'))
a(mk('B', None, 'Chi phí triển khai phim tài liệu “Tam Linh Bách Luyện”'))
a(C(4391)); a(cap('Chi phí triển khai phim tài liệu “Tam Linh Bách Luyện”'))
a(mk('B', None, 'Tổng chi phí toàn dự án'))
a(C(4429)); a(set_text(C(4430), 'Bảng 0. Tổng chi phí toàn dự án Tam Linh Vũ Khúc'))

a(mk('H3', '4.5.6 Vấn đề phát sinh và cách xử lý'))
a(C(4442))
for h, s, e in [(4444, 4445, 4446), (4448, 4449, 4451), (4453, 4454, 4455), (4457, 4458, 4460), (4462, 4463, 4464), (4466, 4467, 4468)]:
    a(H4B(h, re.sub(r'^4\.5\.\d\s+', '', txt(E[h]).strip()))); A(sub(R(s, e)))

# chú thích cho các bảng chưa có
EXTRA_CAP = {4344: 'Lịch trình truyền thông (communication timeline) cho Thiên Linh Tranh Vũ',
             4379: 'Các bài đăng của chuỗi “Tam Linh Khí Fact”',
             4387: 'Mạch truyện và nhân vật trọng tâm trong phim tài liệu “Tam Linh Bách Luyện”'}
NEW = []
for el in OUT:
    NEW.append(el)
    o = ORIGIN.get(id(el))
    if o in EXTRA_CAP:
        NEW.append(cap(EXTRA_CAP[o]))
OUT[:] = NEW

# ================= chỉnh văn bản =================
def fix_all(old, new, must=True):
    n = 0
    for el in OUT:
        for t in el.iter(W('t')):
            if t.text and old in t.text:
                t.text = t.text.replace(old, new); n += 1
    if must and not n:
        raise SystemExit('Không thấy để sửa: ' + old[:70])
    return n

# nhãn tiếng Anh trong thân bài tiếng Việt
for o, n in [('Implementation', 'Triển khai'), ('Participants', 'Thành phần tham dự'),
             ('Representatives of Stakeholders:', 'Đại diện các bên liên quan:'), ('Invited Guests:', 'Khách mời:'),
             ('Offline Communication Activities', 'Hoạt động truyền thông offline'),
             ('Online Communication Activities', 'Hoạt động truyền thông online')]:
    for el in OUT:
        ts = [t for t in el.iter(W('t')) if t.text and t.text.strip() == o]
        for t in ts:
            t.text = t.text.replace(o, n)
fix_all('Online Communication Activities Dự án', 'Hoạt động truyền thông online: Dự án', must=False)

# câu nhạy cảm 4.5.3 -> cách diễn đạt trung lập đã thống nhất
fix_all('Tuy nhiên, Liên đoàn đang trong giai đoạn có biến động nội bộ nên chưa thể đứng ra bảo trợ với tư cách đơn vị. Bên cạnh đó, quan hệ giữa một số bên liên quan nằm ngoài phạm vi dự án cũng khiến việc kết nối với giới chuyên môn gặp thêm trở ngại.',
        'Tuy nhiên, tại thời điểm triển khai, Liên đoàn chưa thể đứng ra bảo trợ với tư cách đơn vị.')

# tham chiếu mục cũ -> mục mới
SEC = [('mục 4.2.1', 'mục 4.4.1'), ('mục 4.2.2', 'mục 4.4.2'), ('mục 4.2.3', 'mục 4.4.3'),
       ('mục 4.3.1', 'mục 4.5.1'), ('mục 4.3.2', 'mục 4.5.2'), ('mục 4.3.3', 'mục 4.5.3'),
       ('trình bày tại mục 4.3;', 'trình bày tại mục 4.5;'), ('tại mục 4.3.', 'tại mục 4.5.'),
       ('và mục 4.4;', 'và mục 4.5.5;'), ('tại mục 4.3;', 'tại mục 4.5;')]
# chỉ áp cho phần chép từ Chương IV cũ (câu mới viết đã dùng số mục mới)
for el in OUT:
    if not (4078 <= ORIGIN.get(id(el), -1) <= 4469):
        continue
    for t in el.iter(W('t')):
        if t.text:
            for o, n in SEC:
                t.text = t.text.replace(o, n)

fix_all('gói thiết kế chung tại mục 4.5.2', 'gói thiết kế chung tại mục 4.5.5')
fix_all('CapCut Pro đã tính tại mục 4.5.2', 'CapCut Pro đã tính tại mục 4.5.5')
fix_all('máy quay ƒ(', 'máy quay (')

# đánh lại số Hình / Bảng theo thứ tự xuất hiện
CAPRE = re.compile(r'^\s*(Bảng|Hình)\s+(\d+)\.')
cnt = {'Bảng': 48, 'Hình': 18}
MAP = {}
paras = [p for el in OUT for p in ([el] if el.tag == W('p') else list(el.iter(W('p'))))]
for p in paras:
    t = txt(p)
    m = CAPRE.match(t)
    if not m:
        continue
    k, old = m.group(1), int(m.group(2))
    cnt[k] += 1
    if old:
        assert (k, old) not in MAP, ('trùng số', k, old)
        MAP[(k, old)] = cnt[k]
    # sửa số ở chính chú thích
    for tn in p.iter(W('t')):
        if tn.text and re.search(k + r'\s+' + str(old) + r'\.', tn.text):
            tn.text = re.sub(k + r'\s+' + str(old) + r'\.', '%s %d.' % (k, cnt[k]), tn.text, count=1)
            break
    else:
        raise SystemExit('Không sửa được số chú thích: ' + t[:60])
    p.set('capdone', '1')
REF = re.compile(r'\b(Bảng|Hình)\s+(\d+)\b')
for p in paras:
    if p.get('capdone'):
        del p.attrib['capdone']
        # phần còn lại của chú thích có thể có tham chiếu khác: bỏ qua
        continue
    for tn in p.iter(W('t')):
        if tn.text:
            tn.text = REF.sub(lambda m: '%s %d' % (m.group(1), MAP[(m.group(1), int(m.group(2)))]) if (m.group(1), int(m.group(2))) in MAP else m.group(0), tn.text)
UNMAPPED = sorted({m.group(0) for p in paras for m in REF.finditer(txt(p))} - {'%s %d' % (k, v) for (k, o), v in MAP.items()})

# tên giải đầy đủ
FULLC = '“Thiên Linh Tranh Vũ” Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
FULLU = '“THIÊN LINH TRANH VŨ” GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026'
PROT = re.compile(r'(?:(?:[Gg]iải|GIẢI)(?: đấu)? )?["“]?Thiên Linh Tranh Vũ["”]?\s*(?:[|–-]\s*)?Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng [Ll]ần thứ I [Nn]ăm 2026')
PROTU = re.compile(r'(?:GIẢI )?["“]?THIÊN LINH TRANH VŨ["”]?\s*(?:[|–-]\s*)?GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026')
def name(s):
    s = PROT.sub('\x02', s); s = PROTU.sub('\x03', s)
    s = tengiai.apply(s)
    s = s.replace(tengiai.FULL, FULLC).replace(tengiai.FULL_UP, FULLU)
    return s.replace('\x02', FULLC).replace('\x03', FULLU)
for el in OUT:
    for tn in el.iter(W('t')):
        if tn.text and ('Tranh Vũ' in tn.text or 'TRANH VŨ' in tn.text):
            tn.text = name(tn.text)

# ================= ghép vào thân tài liệu =================
sect = body.find(W('sectPr'))
for el in list(body.iterchildren()):
    if el is not sect:
        body.remove(el)
for el in OUT:
    sect.addprevious(el)

d.save(out)
print('phần tử:', len(OUT)); print('MAP', MAP); print('Tham chiếu ngoài chương (giữ nguyên):', UNMAPPED)
