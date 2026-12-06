# Hợp đồng tài trợ giữa Công ty Cổ phần DL Media Group và dự án Tam Linh Vũ Khúc
# Bố cục theo mẫu hợp đồng nhóm gửi (06/12/2026): Điều I–VIII, gạch đầu dòng, bảng gói ở Điều II.
# Dùng: python3 src/hop-dong-tai-tro/build.py docs/hop-dong-tai-tro/HOP-DONG-TAI-TRO-DL-MEDIA.docx
# Quyền lợi hạng Bạc lấy từ docs/drive/HỒ SƠ TÀI TRỢ/NỘI DUNG HỒ SƠ TÀI TRỢ.md (mục 3).
# Không điền SĐT, email, CCCD, số tài khoản: để trống cho nhóm tự điền trên bản in.
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as V
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

GIAI='"Thiên Linh Tranh Vũ" Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
TIEN='20.000.000 VNĐ'; CHU='Hai mươi triệu đồng chẵn'
TRONG='.......................................'
d=Document()
s=d.sections[0]; s.page_height=Cm(29.7); s.page_width=Cm(21)
s.top_margin=Cm(2); s.bottom_margin=Cm(2); s.left_margin=Cm(2.2); s.right_margin=Cm(2.2)
st=d.styles['Normal']; st.font.name='Arial'; st.font.size=Pt(11)
st.element.rPr.rFonts.set(qn('w:eastAsia'),'Arial')
st.paragraph_format.line_spacing=1.15; st.paragraph_format.space_after=Pt(3)

def para(parts,align=A.JUSTIFY,after=3,before=0,size=None,cell=None,indent=None,first=None):
    p=(cell.add_paragraph() if cell else d.add_paragraph())
    p.alignment=align; p.paragraph_format.space_after=Pt(after); p.paragraph_format.space_before=Pt(before)
    if indent is not None: p.paragraph_format.left_indent=Cm(indent)
    if first is not None: p.paragraph_format.first_line_indent=Cm(first)
    if isinstance(parts,str): parts=[(parts,'')]
    for t,f in parts:
        r=p.add_run(t); r.bold='b' in f; r.italic='i' in f; r.underline='u' in f
        if size: r.font.size=Pt(size)
    return p
def dieu(ten):
    p=para([(ten,'b')],A.LEFT,4,before=12,size=13); p.paragraph_format.keep_with_next=True
def tieu(t):
    p=para([(t,'b')],A.LEFT,3,before=6); p.paragraph_format.keep_with_next=True
def cham(t,cap=1,cell=None):
    ind=0.9 if cap==1 else 1.9
    return para([('●  ' if cap==1 else '○  ','')]+([(t,'')] if isinstance(t,str) else t),A.JUSTIFY,2,cell=cell,indent=ind,first=-0.5)
def so(n,dam,t): return para([(f'{n}. {dam}: ','b'),(t,'')])
def borders(tb):
    b=OxmlElement('w:tblBorders')
    for k in ('top','left','bottom','right','insideH','insideV'):
        e=OxmlElement('w:'+k); e.set(qn('w:val'),'single'); e.set(qn('w:sz'),'4'); e.set(qn('w:color'),'000000'); b.append(e)
    tb._tbl.tblPr.append(b)
def shade(c,color='F2F2F2'):
    sh=OxmlElement('w:shd'); sh.set(qn('w:val'),'clear'); sh.set(qn('w:color'),'auto'); sh.set(qn('w:fill'),color)
    c._tc.get_or_add_tcPr().append(sh)
def ctext(c,parts,align=A.LEFT,shd=False):
    c._tc.remove(c.paragraphs[0]._p) if c.paragraphs and not c.paragraphs[0].text else None
    if shd: shade(c)
    c.vertical_alignment=V.CENTER
    return para(parts,align,2,cell=c)
def nosplit(tb):
    for r in tb.rows: r._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))

# ---- Tiêu đề
para([('HỢP ĐỒNG TÀI TRỢ DỰ ÁN TỐT NGHIỆP','b')],A.CENTER,4,size=16)
para([('Số hợp đồng: DLM/Fall2026/HĐTT','i')],A.CENTER,0)
para([('Ngày ký: ..... /..... /2026','i')],A.CENTER,10)

# ---- Điều I
dieu('ĐIỀU I. THÔNG TIN CÁC BÊN')
tieu('Bên A (Nhà tài trợ): Công ty Cổ phần DL Media Group')
cham([('Đại diện: ',''),('Nguyễn Văn Lâm','b')]); cham('Chức vụ: Giám đốc')
cham('Địa chỉ: '+TRONG*2); cham('Mã số thuế: '+TRONG); cham('Hotline: '+TRONG); cham('Email: '+TRONG)
tieu('Bên B (Bên nhận tài trợ): Dự án "Tam Linh Vũ Khúc"')
cham([('Họ tên đại diện: ',''),('Nguyễn Minh Trang','b'),(' – Trưởng nhóm dự án','')])
cham('Nhóm đồ án: Tam Linh Vũ Khúc – nhóm GRA497_G23, Ngành Công nghệ Truyền thông – Bộ môn Truyền thông Đa phương tiện – Trường Đại học FPT cơ sở Hà Nội')
cham('SĐT: '+TRONG); cham('Email: '+TRONG)

# ---- Điều II
dieu('ĐIỀU II. PHẠM VI TÀI TRỢ')
para('Bên A tài trợ cho Bên B để thực hiện dự án "Tam Linh Vũ Khúc" – chiến dịch truyền thông tôn vinh nghệ thuật Lân Sư Rồng, trong đó có hoạt động trọng tâm là '+GIAI+', diễn ra ngày 21–22/11/2026 tại Trường Đại học FPT Hà Nội, theo hạng tài trợ cụ thể như sau:')
tieu('1. Hạng tài trợ: NHÀ TÀI TRỢ BẠC')
W=(3.2,10.0,3.4)
tb=d.add_table(rows=3,cols=3); tb.autofit=False; borders(tb)
for col,w in zip(tb.columns,W): col.width=Cm(w)
for r in tb.rows:
    for c,w in zip(r.cells,W): c.width=Cm(w)
h=tb.rows[0].cells
for c,t in zip(h,('Hạng tài trợ','Hạng mục quyền lợi','Giá trị (VNĐ)')): ctext(c,[(t,'b')],A.CENTER,True)
r=tb.rows[1].cells
ctext(r[0],[('NHÀ TÀI TRỢ BẠC','b')],A.CENTER)
c=r[1]; c._tc.remove(c.paragraphs[0]._p)
for t in ['Đăng tải các bài truyền thông giới thiệu và tri ân Bên A trên Fanpage chính thức của dự án "Tam Linh Vũ Khúc" (chi tiết tại mục 2 Điều này).',
          'In logo Bên A trên các ấn phẩm truyền thông của dự án (banner, standee, poster, avatar, cover, backdrop…); logo xuất hiện trong các ấn phẩm, hình ảnh, video truyền thông.',
          'Đề cập tên Bên A trong thông cáo báo chí gửi tới các phương tiện truyền thông về dự án.',
          'Phát tờ rơi và đặt standee của Bên A tại địa điểm tổ chức giải đấu.',
          'Gắn logo Bên A trong email và form đăng ký tham gia giải đấu.',
          'Hỗ trợ chia sẻ, đánh giá và tương tác tích cực cho Fanpage chính thức của Bên A.',
          'Thiệp mời danh dự (hàng ghế VIP); MC giới thiệu, xướng tên tại giải; nhận hoa và certificate Nhà tài trợ.',
          'Xuất hiện trong video tổng kết dự án và sản phẩm hậu kỳ sự kiện.']:
    p=para([('- '+t,'')],A.LEFT,2,cell=c,size=10)
ctext(r[2],[(TIEN.replace(' VNĐ',''),'b')],A.CENTER)
m=tb.rows[2].cells[0].merge(tb.rows[2].cells[1])
ctext(m,[('TỔNG GIÁ TRỊ TÀI TRỢ','b')],A.CENTER,True); ctext(tb.rows[2].cells[2],[(TIEN,'b')],A.CENTER,True)
nosplit(tb); para('',after=2)

tieu('2. Danh mục bài truyền thông về Bên A trên Fanpage dự án (điều kiện thanh toán)')
W2=(1.4,7.2,3.9,4.1)
rows=[('STT','Hạng mục bài truyền thông','Thời gian dự kiến','Minh chứng nghiệm thu'),
      ('1','Bài công bố, giới thiệu Công ty Cổ phần DL Media Group – Nhà tài trợ Bạc của dự án','Trước ngày diễn ra giải đấu','Đường dẫn bài đăng, ảnh chụp màn hình'),
      ('2','Logo Bên A trên các ấn phẩm truyền thông giải đấu đăng trên Fanpage (poster, avatar, cover, key visual…)','Trong suốt thời gian truyền thông giải đấu','Đường dẫn bài đăng, ảnh chụp màn hình'),
      ('3','Bài tri ân các đơn vị tài trợ giải đấu, có nhắc tên và logo Bên A','Sau giải đấu (dự kiến 24/11/2026)','Đường dẫn bài đăng, ảnh chụp màn hình')]
t2=d.add_table(rows=len(rows),cols=4); t2.autofit=False; borders(t2)
for col,w in zip(t2.columns,W2): col.width=Cm(w)
for i,(row,cells) in enumerate(zip(rows,t2.rows)):
    for c,w,t in zip(cells.cells,W2,row):
        c.width=Cm(w); ctext(c,[(t,'b' if i==0 else '')],A.CENTER if (i==0 or w<1.6) else A.LEFT,i==0)
nosplit(t2); para('',after=2)
para('Kênh đăng tải: Fanpage chính thức của dự án "Tam Linh Vũ Khúc" trên Facebook. Hai bên có thể thống nhất bổ sung hạng mục bằng văn bản hoặc tin nhắn xác nhận.')

# ---- Điều III
dieu('ĐIỀU III. QUYỀN LỢI HAI BÊN')
tieu('1. Bên A (Nhà tài trợ):')
for t in ['Được hưởng đầy đủ các quyền lợi của Nhà tài trợ Bạc nêu tại Điều II.',
          'Tên Bên A được nhắc đến chính thức trong các hoạt động truyền thông trước, trong và sau dự án với tư cách Nhà tài trợ.',
          'Được xem trước và góp ý nội dung các bài truyền thông về Bên A trước khi đăng tải.',
          'Được cử người đến giám sát, hỗ trợ và tham gia các hoạt động cùng Ban Tổ chức để bảo đảm tính minh bạch trong triển khai.',
          'Được nhận báo cáo tổng kết và báo cáo tài chính của dự án sau khi dự án kết thúc.',
          'Được ưu tiên trở thành đối tác chiến lược cho các mùa giải tiếp theo và các dự án liên kết; nhận hỗ trợ truyền thông từ dự án cho các dự án sau này của Bên A.']: cham(t)
tieu('2. Bên B (Bên nhận tài trợ):')
for t in ['Được nhận đầy đủ giá trị tài trợ theo Điều VI sau khi hoàn thành các bài truyền thông về Bên A trên Fanpage dự án và hai bên hoàn tất nghiệm thu.',
          'Được sử dụng tên, logo của Bên A trên các ấn phẩm và kênh truyền thông của dự án trong phạm vi Hợp đồng.',
          'Được chủ động sử dụng khoản tài trợ cho các hoạt động phục vụ dự án.']: cham(t)

# ---- Điều IV
dieu('ĐIỀU IV. NGHĨA VỤ CỦA CÁC BÊN')
tieu('1. Bên A (Nhà tài trợ):')
so(1,'Cung cấp thông tin','Bên A có trách nhiệm cung cấp logo, thông tin giới thiệu và các tư liệu cần thiết để Bên B thực hiện quyền lợi truyền thông.')
so(2,'Duyệt nội dung','Phản hồi, góp ý hoặc duyệt bản thảo các bài truyền thông về Bên A trong vòng 02 (hai) ngày làm việc kể từ khi nhận được từ Bên B, theo quy trình tại Điều V.')
so(3,'Thanh toán','Thanh toán đầy đủ, đúng hạn giá trị tài trợ theo các điều khoản tại Điều VI.')
tieu('2. Bên B (Bên nhận tài trợ):')
so(1,'Thực hiện đúng quyền lợi','Bên B có trách nhiệm thực hiện đầy đủ và đúng các hạng mục quyền lợi của Bên A đã cam kết tại Điều II.')
so(2,'Sử dụng thương hiệu đúng quy định','Sử dụng tên, logo và hình ảnh của Bên A đúng mục đích, đúng tỷ lệ và màu sắc; không tự ý chỉnh sửa logo khi chưa có sự đồng ý của Bên A.')
so(3,'Bảo đảm nội dung','Nội dung truyền thông tuân thủ quy định của pháp luật, không gây ảnh hưởng tiêu cực đến hình ảnh và uy tín của Bên A.')
so(4,'Sử dụng tài trợ minh bạch','Sử dụng khoản tài trợ đúng mục đích phục vụ dự án; gửi Bên A báo cáo tổng kết và báo cáo tài chính sau khi dự án kết thúc.')
so(5,'Phối hợp và cập nhật thông tin','Chủ động cập nhật cho Bên A tiến độ dự án, lịch đăng bài và mọi thay đổi về thời gian, địa điểm tổ chức giải đấu.')

# ---- Điều V
dieu('ĐIỀU V. THỜI GIAN VÀ TIẾN ĐỘ CHUNG')
tieu('1. Thời gian triển khai:')
cham('Thời gian triển khai được tính từ thời điểm hai bên xác nhận và ký kết Hợp đồng, thực hiện theo kế hoạch đồ án FPTU kỳ Fall 2026.')
cham('Các quyền lợi truyền thông được triển khai trước, trong và sau '+GIAI+' (ngày 21–22/11/2026), theo mốc thời gian dự kiến tại mục 2 Điều II.')
tieu('2. Quy trình duyệt nội dung:')
cham('Trước khi đăng tải, Bên B gửi bản thảo các bài truyền thông về Bên A để Bên A xem trước.')
cham('Bên A tổng hợp góp ý và gửi cho Bên B theo từng đợt. Nếu hết 02 (hai) ngày làm việc mà Bên A không phản hồi, bản thảo được xem là đã được Bên A đồng ý.')
tieu('3. Nghiệm thu:')
cham('Sau khi đăng tải đủ các bài truyền thông theo mục 2 Điều II, Bên B gửi Bên A danh sách đường dẫn bài đăng kèm ảnh chụp màn hình làm minh chứng.')
cham('Cụ thể:')
cham('Bên A có thời hạn 03 (ba) ngày làm việc kể từ khi nhận minh chứng để xác nhận nghiệm thu hoặc yêu cầu Bên B bổ sung, chỉnh sửa (nếu có).',2)
cham('Nếu hết thời hạn 03 (ba) ngày làm việc mà Bên A không phản hồi, các hạng mục được mặc định xem là đã nghiệm thu hoàn tất.',2)
tieu('4. Xử lý phát sinh:')
cham('Trường hợp thời gian, địa điểm tổ chức giải đấu thay đổi hoặc phát sinh vấn đề ngoài kế hoạch, hai bên có trách nhiệm chủ động thông báo, trao đổi và thống nhất phương án điều chỉnh phù hợp. Các quyền lợi của Bên A vẫn được bảo đảm theo thời gian mới.')

# ---- Điều VI
dieu('ĐIỀU VI. GIÁ TRỊ TÀI TRỢ VÀ THANH TOÁN')
para([('1. Giá trị tài trợ: ','b'),('Theo Điều II.','')])
para([('2. Hình thức thanh toán: ','b'),('Chuyển khoản.','')])
tieu('3. Thông tin thanh toán (Tài khoản nhận tài trợ của Bên B):')
cham('Chủ tài khoản: '+TRONG); cham('Số tài khoản: '+TRONG); cham('Ngân hàng: '+TRONG)
tieu('4. Phương thức và tiến độ thanh toán:')
para([('- Tổng giá trị tài trợ: ',''),(TIEN,'b'),(f' (Bằng chữ: {CHU}). Bên A thanh toán cho Bên B ','' ),('01 (một) lần','b'),(', cụ thể như sau:','')])
cham([('Giá trị thanh toán: ',''),('100% giá trị tài trợ, tương đương '+TIEN,'b'),(f' (Bằng chữ: {CHU}).','')])
cham([('Thời điểm thanh toán: ',''),('Sau khi Bên B hoàn thành các bài truyền thông về Bên A trên Fanpage chính thức của dự án','b'),(' theo mục 2 Điều II và hai bên hoàn tất nghiệm thu theo mục 3 Điều V.','')])
cham('Thời hạn thanh toán: Trong vòng 07 (bảy) ngày làm việc kể từ ngày hoàn tất nghiệm thu.')
cham('Bên A gửi biên lai hoặc xác nhận giao dịch cho Bên B sau khi chuyển khoản để hai bên đối chiếu.')
tieu('5. Quy định thực hiện:')
cham('Bên A chỉ thực hiện chuyển khoản khi đồng thời đáp ứng các điều kiện sau:')
for t in ['Bên B đã đăng tải đầy đủ các bài truyền thông về Bên A trên Fanpage dự án theo mục 2 Điều II;',
          'Bên B đã gửi đầy đủ đường dẫn và ảnh chụp màn hình làm minh chứng;',
          'Hai bên đã hoàn tất nghiệm thu theo mục 3 Điều V.']: cham(t,2)
cham('Trường hợp Bên B chưa hoàn thành hoặc hoàn thành chưa đầy đủ các bài truyền thông, Bên A có quyền tạm hoãn thanh toán cho đến khi Bên B hoàn thành, mà không bị xem là vi phạm Hợp đồng.')
cham('Trường hợp Bên A chậm thanh toán quá thời hạn trên mà không có lý do chính đáng, Bên B có quyền gửi văn bản đề nghị Bên A thực hiện nghĩa vụ thanh toán.')

# ---- Điều VII
dieu('ĐIỀU VII. DUY TRÌ VÀ CHỈNH SỬA NỘI DUNG TRUYỀN THÔNG')
tieu('1. Duy trì bài đăng:')
cham('Các bài truyền thông về Bên A được giữ nguyên trên Fanpage dự án sau khi đăng tải, không bị gỡ bỏ khi chưa có sự đồng ý của Bên A.')
tieu('2. Chỉnh sửa thông tin:')
cham('Trường hợp thông tin về Bên A trong bài đăng chưa chính xác (tên, logo, nội dung giới thiệu…), Bên B có trách nhiệm chỉnh sửa trong vòng 01 (một) ngày làm việc kể từ khi nhận được yêu cầu của Bên A.')
tieu('3. Yêu cầu phát sinh:')
cham('Các yêu cầu truyền thông bổ sung ngoài phạm vi Điều II sẽ được hai bên trao đổi và thống nhất riêng bằng văn bản.')

# ---- Điều VIII
dieu('ĐIỀU VIII. ĐIỀU KHOẢN CHUNG')
for t in ['Hai bên cam kết thực hiện đúng các điều khoản trong Hợp đồng.',
          'Hợp đồng có hiệu lực từ ngày ký đến khi hai bên hoàn thành toàn bộ nghĩa vụ.',
          'Hợp đồng được lập thành 02 bản, mỗi bên giữ 01 bản có giá trị như nhau.',
          'Mọi sửa đổi, bổ sung Hợp đồng phải được hai bên thống nhất bằng văn bản.',
          'Mọi tranh chấp phát sinh được ưu tiên giải quyết bằng thương lượng, công bằng, thiện chí hòa giải. Trường hợp không thương lượng được, một trong hai bên có quyền đưa tranh chấp ra Tòa án nhân dân có thẩm quyền.',
          'Mọi thông tin, dữ liệu của hai bên được giữ kín, không chia sẻ cho bên thứ ba ngoài phạm vi thực hiện Hợp đồng.']: cham(t)
tieu('Điều khoản bất khả kháng:')
para('Trong trường hợp xảy ra các sự việc bất khả kháng nằm ngoài khả năng kiểm soát hợp lý của một trong hai bên, bao gồm nhưng không giới hạn ở các trường hợp sau:')
for t in ['Thiên tai (bão, lũ lụt, động đất, hỏa hoạn, dịch bệnh nghiêm trọng…).',
          'Quyết định của cơ quan nhà nước có thẩm quyền hoặc của Nhà trường làm thay đổi, tạm hoãn hoặc hủy giải đấu.',
          'Sự cố kỹ thuật nghiêm trọng (lỗi hệ thống, gián đoạn nền tảng, mất quyền truy cập Fanpage…).',
          'Các sự kiện khác không thể dự đoán và không thể khắc phục dù đã áp dụng mọi biện pháp hợp lý.']: cham(t)
para('Thì bên bị ảnh hưởng phải thông báo cho bên còn lại trong thời gian sớm nhất có thể qua thông tin liên hệ. Trong trường hợp này, hai bên sẽ cùng thỏa thuận phương án xử lý phù hợp, bao gồm nhưng không giới hạn ở: gia hạn thời gian thực hiện, điều chỉnh tiến độ, điều chỉnh quyền lợi hoặc tạm dừng Hợp đồng mà không bên nào bị xem là vi phạm nghĩa vụ hợp đồng.')

# ---- Chữ ký
p=para([('ĐẠI DIỆN HAI BÊN','b')],A.CENTER,6,before=14); p.paragraph_format.keep_with_next=True
tb=d.add_table(rows=1,cols=2); tb.autofit=False
for col in tb.columns: col.width=Cm(8.3)
for c,(ben,ten,ghi) in zip(tb.rows[0].cells,[('ĐẠI DIỆN BÊN A','Nguyễn Văn Lâm','(Ký, ghi rõ họ tên và đóng dấu)'),('ĐẠI DIỆN BÊN B','Nguyễn Minh Trang','(Ký và ghi rõ họ tên)')]):
    c.width=Cm(8.3); c._tc.remove(c.paragraphs[0]._p)
    para([(ben,'b')],A.CENTER,0,cell=c); para([(ghi,'i')],A.CENTER,64,size=10,cell=c); para([(ten,'b')],A.CENTER,0,cell=c)
nosplit(tb)
d.save(sys.argv[1])
