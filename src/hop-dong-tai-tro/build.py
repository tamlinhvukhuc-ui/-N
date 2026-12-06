# Hợp đồng tài trợ giữa Công ty Cổ phần DL Media Group và dự án Tam Linh Vũ Khúc
# Dùng: python3 src/hop-dong-tai-tro/build.py docs/hop-dong-tai-tro/HOP-DONG-TAI-TRO-DL-MEDIA.docx
# Quyền lợi hạng Bạc lấy từ docs/drive/HỒ SƠ TÀI TRỢ/NỘI DUNG HỒ SƠ TÀI TRỢ.md (mục 3).
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

GIAI='"Thiên Linh Tranh Vũ" Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
d=Document()
s=d.sections[0]; s.page_height=Cm(29.7); s.page_width=Cm(21)
s.top_margin=Cm(2); s.bottom_margin=Cm(2); s.left_margin=Cm(3); s.right_margin=Cm(2)
st=d.styles['Normal']; st.font.name='Times New Roman'; st.font.size=Pt(13)
st.element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman')
st.paragraph_format.line_spacing=1.15; st.paragraph_format.space_after=Pt(4)

def para(parts,align=A.JUSTIFY,after=4,before=0,size=None,cell=None,indent=None):
    p=(cell.add_paragraph() if cell else d.add_paragraph())
    p.alignment=align; p.paragraph_format.space_after=Pt(after); p.paragraph_format.space_before=Pt(before)
    if indent is not None: p.paragraph_format.left_indent=Cm(indent)
    if isinstance(parts,str): parts=[(parts,'')]
    for t,f in parts:
        r=p.add_run(t); r.bold='b' in f; r.italic='i' in f; r.underline='u' in f
        if size: r.font.size=Pt(size)
    return p
def dieu(so,ten): para([(f'ĐIỀU {so}. {ten.upper()}','b')],A.LEFT,4,before=10).paragraph_format.keep_with_next=True
def nosplit(tb):
    for r in tb.rows:
        trPr=r._tr.get_or_add_trPr(); e=OxmlElement('w:cantSplit'); trPr.append(e)
def muc(t,indent=0): return para(t,indent=indent)
def gach(t): return para('– '+t if isinstance(t,str) else [('– ','')]+t,indent=0.6)
def borders(tb):
    tblPr=tb._tbl.tblPr; b=OxmlElement('w:tblBorders')
    for k in ('top','left','bottom','right','insideH','insideV'):
        e=OxmlElement('w:'+k); e.set(qn('w:val'),'single'); e.set(qn('w:sz'),'4'); e.set(qn('w:color'),'000000'); b.append(e)
    tblPr.append(b)
def table(widths,rows,head=True):
    tb=d.add_table(rows=0,cols=len(widths)); tb.autofit=False; borders(tb)
    for i,row in enumerate(rows):
        cells=tb.add_row().cells
        for c,w,t in zip(cells,widths,row):
            c.width=Cm(w); p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(2)
            p.alignment=A.CENTER if (i==0 and head) or w<1.6 else A.LEFT
            r=p.add_run(t); r.font.size=Pt(12); r.bold=(i==0 and head)
    for col,w in zip(tb.columns,widths): col.width=Cm(w)
    d.add_paragraph().paragraph_format.space_after=Pt(0)
    return tb

# ---- Phần đầu
para([('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM','b')],A.CENTER,0)
para([('Độc lập – Tự do – Hạnh phúc','bu')],A.CENTER,14)
para([('Số: ......./2026/HĐTT/DLM-TLVK','i')],A.CENTER,14,size=12)
para([('HỢP ĐỒNG TÀI TRỢ','b')],A.CENTER,2,size=16)
para([('Về việc tài trợ dự án "TAM LINH VŨ KHÚC"','b')],A.CENTER,14)

for t in ['Căn cứ Bộ luật Dân sự số 91/2015/QH13 được Quốc hội nước Cộng hòa xã hội chủ nghĩa Việt Nam thông qua ngày 24/11/2015;',
          'Căn cứ Luật Quảng cáo số 16/2012/QH13 và các văn bản sửa đổi, bổ sung, hướng dẫn thi hành;',
          'Căn cứ Hồ sơ tài trợ dự án "Tam Linh Vũ Khúc" và nhu cầu, khả năng của hai bên.']:
    para([(t,'i')],after=2)
para('Hôm nay, ngày ..... tháng ..... năm 2026, tại ........................................................, chúng tôi gồm:',before=8,after=8)

para([('BÊN TÀI TRỢ (BÊN A): CÔNG TY CỔ PHẦN DL MEDIA GROUP','b')],A.LEFT,2)
for k,v in [('Đại diện','Ông Nguyễn Văn Lâm'),('Chức vụ','Giám đốc'),('Địa chỉ trụ sở','..................................................................................'),
            ('Mã số thuế','..................................................................................'),('Điện thoại','..................................................................................')]:
    para([(f'{k}: ',''),(v,'b' if k=='Đại diện' else '')],A.LEFT,1,indent=0.6)
para([('BÊN NHẬN TÀI TRỢ (BÊN B): DỰ ÁN "TAM LINH VŨ KHÚC"','b')],A.LEFT,2,before=8)
for k,v in [('Đơn vị thực hiện','Nhóm sinh viên GRA497_G23, Ngành Công nghệ Truyền thông – Bộ môn Truyền thông Đa phương tiện – Trường Đại học FPT cơ sở Hà Nội'),
            ('Đại diện','Bà Nguyễn Minh Trang'),('Chức vụ','Trưởng nhóm dự án'),('Số CCCD','.................................  Ngày cấp: ................  Nơi cấp: ......................'),
            ('Điện thoại','..................................................................................'),
            ('Số tài khoản','..................................................................................'),
            ('Chủ tài khoản','..................................................................................'),
            ('Tại ngân hàng','..................................................................................')]:
    para([(f'{k}: ',''),(v,'b' if k=='Đại diện' else '')],A.LEFT,1,indent=0.6)
para('Sau khi trao đổi, hai bên thống nhất ký kết Hợp đồng tài trợ (sau đây gọi là "Hợp đồng") với các điều khoản sau:',before=8)

dieu(1,'Nội dung tài trợ')
muc('1.1. Bên A đồng ý tài trợ cho Bên B để thực hiện dự án "Tam Linh Vũ Khúc" – chiến dịch truyền thông tôn vinh nghệ thuật Lân Sư Rồng, trong đó có hoạt động trọng tâm là '+GIAI+', diễn ra ngày 21–22/11/2026 tại Trường Đại học FPT Hà Nội.')
muc([('1.2. Bên A tham gia dự án với danh nghĩa ',''),('Nhà tài trợ Bạc','b'),(' và được hưởng các quyền lợi quy định tại Điều 4 và Phụ lục 01 của Hợp đồng.','')])
muc('1.3. Hình thức tài trợ: tài trợ bằng tiền, thanh toán bằng hình thức chuyển khoản.')

dieu(2,'Giá trị tài trợ')
muc([('2.1. Tổng giá trị tài trợ: ',''),('20.000.000 VNĐ','b'),(' (Bằng chữ: ',''),('Hai mươi triệu đồng chẵn','bi'),(').','')])
muc('2.2. Giá trị trên là giá trị trọn gói cho toàn bộ quyền lợi Nhà tài trợ Bạc nêu tại Hợp đồng. Bên B không yêu cầu Bên A thanh toán thêm bất kỳ khoản chi phí nào khác để thực hiện các quyền lợi này.')

dieu(3,'Phương thức và điều kiện thanh toán')
muc('3.1. Bên A thanh toán một (01) lần toàn bộ giá trị tài trợ bằng hình thức chuyển khoản vào tài khoản của Bên B nêu tại phần đầu Hợp đồng.')
muc([('3.2. Điều kiện thanh toán: ',''),('Bên A chỉ chuyển khoản sau khi Bên B đã hoàn thành việc đăng tải các bài truyền thông về Bên A trên Fanpage chính thức của dự án "Tam Linh Vũ Khúc"','b'),(' theo danh mục tại Phụ lục 01, và hai bên đã ký Biên bản nghiệm thu quy định tại Điều 7.','')])
muc('3.3. Thời hạn thanh toán: trong vòng 07 (bảy) ngày làm việc kể từ ngày hai bên ký Biên bản nghiệm thu.')
muc('3.4. Nội dung chuyển khoản: "DL Media Group tai tro du an Tam Linh Vu Khuc – HĐ số ......./2026/HĐTT/DLM-TLVK". Phí chuyển khoản (nếu có) do Bên A chịu.')

dieu(4,'Quyền lợi của Bên A')
muc('Với danh nghĩa Nhà tài trợ Bạc, Bên A được hưởng các quyền lợi sau:')
muc([('4.1. Quyền lợi truyền thông trên Fanpage dự án (điều kiện thanh toán): ','b'),('Bên B đăng tải các bài truyền thông giới thiệu và tri ân Bên A trên Fanpage chính thức của dự án "Tam Linh Vũ Khúc" theo danh mục tại Phụ lục 01.','')])
muc([('4.2. Quyền lợi quảng bá khác:','b')])
for t in ['Logo của Bên A được in trên các ấn phẩm truyền thông của dự án (banner, standee, poster, avatar, cover, backdrop…) và xuất hiện trong các ấn phẩm, hình ảnh, video truyền thông của dự án;',
          'Tên Bên A được đề cập trong thông cáo báo chí gửi tới các phương tiện truyền thông về dự án;',
          'Bên A được phát tờ rơi và đặt standee của mình tại địa điểm tổ chức giải đấu;',
          'Logo Bên A được gắn trong email và form đăng ký tham gia giải đấu;',
          'Bên B hỗ trợ chia sẻ, đánh giá và tương tác tích cực cho Fanpage chính thức của Bên A;',
          'Bên A nhận được sự hỗ trợ truyền thông từ dự án cho các dự án sau này của Bên A.']: gach(t)
muc([('4.3. Quyền lợi danh dự:','b')])
for t in ['Nhận thiệp mời danh dự tham dự giải đấu (hàng ghế VIP);',
          'Được MC giới thiệu, xướng tên và nhận lời cảm ơn trân trọng từ Ban Tổ chức tại giải đấu;',
          'Nhận hoa và giấy chứng nhận (certificate) Nhà tài trợ từ Ban Tổ chức;',
          'Xuất hiện trong video tổng kết dự án và các sản phẩm hậu kỳ sự kiện;',
          'Được ưu tiên trở thành đối tác chiến lược cho các mùa giải tiếp theo và các dự án liên kết.']: gach(t)

dieu(5,'Quyền và nghĩa vụ của Bên A')
for t in ['5.1. Cung cấp cho Bên B logo, thông tin giới thiệu và các tư liệu cần thiết để Bên B thực hiện quyền lợi truyền thông.',
          '5.2. Phản hồi, góp ý hoặc duyệt nội dung các bài truyền thông về Bên A trong vòng 02 (hai) ngày làm việc kể từ khi nhận được bản thảo từ Bên B.',
          '5.3. Thanh toán đầy đủ, đúng hạn giá trị tài trợ theo Điều 2 và Điều 3.',
          '5.4. Được cử người đến giám sát, hỗ trợ và tham gia các hoạt động cùng Ban Tổ chức để bảo đảm tính minh bạch trong triển khai.',
          '5.5. Được yêu cầu Bên B chỉnh sửa nội dung truyền thông nếu thông tin về Bên A chưa chính xác.']: muc(t)

dieu(6,'Quyền và nghĩa vụ của Bên B')
for t in ['6.1. Thực hiện đầy đủ, đúng nội dung các quyền lợi của Bên A nêu tại Điều 4 và Phụ lục 01.',
          '6.2. Gửi bản thảo các bài truyền thông về Bên A để Bên A xem trước khi đăng; sử dụng logo, tên và hình ảnh của Bên A đúng mục đích, không tự ý chỉnh sửa logo.',
          '6.3. Bảo đảm nội dung truyền thông tuân thủ quy định của pháp luật, không gây ảnh hưởng tiêu cực đến hình ảnh của Bên A.',
          '6.4. Sử dụng khoản tài trợ đúng mục đích phục vụ dự án; gửi Bên A báo cáo tổng kết và báo cáo tài chính của dự án sau khi dự án kết thúc.',
          '6.5. Được nhận đầy đủ giá trị tài trợ theo Điều 2 sau khi hoàn thành các bài truyền thông về Bên A trên Fanpage dự án và ký Biên bản nghiệm thu.']: muc(t)

dieu(7,'Nghiệm thu')
for t in ['7.1. Sau khi đăng tải đủ các bài truyền thông theo Phụ lục 01, Bên B gửi Bên A danh sách đường dẫn (link) bài đăng kèm ảnh chụp màn hình làm minh chứng.',
          '7.2. Trong vòng 03 (ba) ngày làm việc kể từ khi nhận được minh chứng, Bên A kiểm tra và cùng Bên B ký Biên bản nghiệm thu. Nếu có nội dung chưa đạt, Bên A thông báo để Bên B bổ sung, chỉnh sửa trước khi nghiệm thu.',
          '7.3. Biên bản nghiệm thu là căn cứ để Bên A thực hiện thanh toán theo Điều 3.']: muc(t)

dieu(8,'Thay đổi và trường hợp bất khả kháng')
for t in ['8.1. Trường hợp thời gian, địa điểm tổ chức giải đấu thay đổi, Bên B có trách nhiệm thông báo bằng văn bản hoặc tin nhắn cho Bên A trong thời gian sớm nhất. Các quyền lợi của Bên A vẫn được bảo đảm theo thời gian mới.',
          '8.2. Trường hợp bất khả kháng theo quy định của pháp luật khiến một bên không thể thực hiện nghĩa vụ, bên đó phải thông báo cho bên kia và hai bên cùng thương lượng phương án xử lý. Bên gặp sự kiện bất khả kháng không phải chịu trách nhiệm về việc không thực hiện được nghĩa vụ trong thời gian xảy ra sự kiện đó.']: muc(t)

dieu(9,'Vi phạm và chấm dứt Hợp đồng')
for t in ['9.1. Nếu Bên B không hoàn thành các bài truyền thông về Bên A trên Fanpage dự án theo Phụ lục 01, Bên A có quyền tạm hoãn thanh toán cho đến khi Bên B hoàn thành, hoặc hai bên thỏa thuận điều chỉnh giá trị tài trợ tương ứng.',
          '9.2. Nếu Bên A chậm thanh toán quá thời hạn tại Điều 3.3 mà không có lý do chính đáng, Bên B có quyền gửi văn bản đề nghị Bên A thực hiện nghĩa vụ thanh toán.',
          '9.3. Hợp đồng chấm dứt khi hai bên đã hoàn thành nghĩa vụ, hoặc theo thỏa thuận chấm dứt bằng văn bản của hai bên.']: muc(t)

dieu(10,'Giải quyết tranh chấp')
muc('Mọi tranh chấp phát sinh trong quá trình thực hiện Hợp đồng sẽ được hai bên giải quyết trên tinh thần thương lượng, hợp tác. Trường hợp không thương lượng được, một trong hai bên có quyền đưa tranh chấp ra Tòa án nhân dân có thẩm quyền để giải quyết theo quy định của pháp luật.')

dieu(11,'Điều khoản chung')
for t in ['11.1. Hợp đồng có hiệu lực kể từ ngày ký đến khi hai bên hoàn thành toàn bộ nghĩa vụ.',
          '11.2. Mọi sửa đổi, bổ sung Hợp đồng phải được hai bên thống nhất bằng văn bản (phụ lục hợp đồng). Phụ lục 01 là bộ phận không tách rời của Hợp đồng.',
          '11.3. Hợp đồng gồm 11 điều và 01 phụ lục, được lập thành 02 (hai) bản có giá trị pháp lý như nhau, mỗi bên giữ 01 (một) bản.']: muc(t)

d.add_paragraph().paragraph_format.space_after=Pt(4)
tb=d.add_table(rows=1,cols=2); tb.autofit=False
for col in tb.columns: col.width=Cm(8)
for c in tb.rows[0].cells: c.width=Cm(8)
for c,(ben,cv,ten) in zip(tb.rows[0].cells,[('ĐẠI DIỆN BÊN A','GIÁM ĐỐC','Nguyễn Văn Lâm'),('ĐẠI DIỆN BÊN B','TRƯỞNG NHÓM DỰ ÁN','Nguyễn Minh Trang')]):
    c._tc.remove(c.paragraphs[0]._p)
    para([(ben,'b')],A.CENTER,0,cell=c); para([(cv,'b')],A.CENTER,0,cell=c)
    para([('(Ký, ghi rõ họ tên' + (' và đóng dấu)' if ben.endswith('A') else ')'),'i')],A.CENTER,70,size=11,cell=c)
    para([(ten,'b')],A.CENTER,0,cell=c)

nosplit(tb)
# ---- Phụ lục
d.add_page_break()
para([('PHỤ LỤC 01','b')],A.CENTER,2,size=14)
para([('DANH MỤC BÀI TRUYỀN THÔNG VỀ BÊN A TRÊN FANPAGE DỰ ÁN','b')],A.CENTER,2)
para([('(Kèm theo Hợp đồng tài trợ số ......./2026/HĐTT/DLM-TLVK)','i')],A.CENTER,10,size=12)
muc('Kênh đăng tải: Fanpage chính thức của dự án "Tam Linh Vũ Khúc" trên Facebook.')
table([1.2,5.6,4.0,5.2],[
    ['STT','Hạng mục bài truyền thông','Thời gian dự kiến','Minh chứng nghiệm thu'],
    ['1','Bài công bố, giới thiệu Công ty Cổ phần DL Media Group – Nhà tài trợ Bạc của dự án','Trước ngày diễn ra giải đấu','Đường dẫn bài đăng, ảnh chụp màn hình'],
    ['2','Logo Bên A xuất hiện trên các ấn phẩm truyền thông giải đấu đăng trên Fanpage (poster, avatar, cover, key visual…)','Trong suốt thời gian truyền thông giải đấu','Đường dẫn bài đăng, ảnh chụp màn hình'],
    ['3','Bài tri ân các đơn vị tài trợ giải đấu, có nhắc tên và logo Bên A','Sau giải đấu (dự kiến 24/11/2026)','Đường dẫn bài đăng, ảnh chụp màn hình'],
    ['4','Hạng mục khác (nếu hai bên thống nhất bổ sung)','........................','........................'],
])
muc('Ghi chú: Bên A được xem trước và góp ý nội dung từng bài theo Điều 5.2. Sau khi Bên B hoàn thành các hạng mục trên và hai bên ký Biên bản nghiệm thu, Bên A thực hiện chuyển khoản 20.000.000 VNĐ (Hai mươi triệu đồng chẵn) theo Điều 3.')

d.add_paragraph().paragraph_format.space_after=Pt(4)
tb=d.add_table(rows=1,cols=2); tb.autofit=False
for col in tb.columns: col.width=Cm(8)
for c,ben in zip(tb.rows[0].cells,['ĐẠI DIỆN BÊN A','ĐẠI DIỆN BÊN B']):
    c.width=Cm(8); c._tc.remove(c.paragraphs[0]._p)
    para([(ben,'b')],A.CENTER,0,cell=c); para([('(Ký, ghi rõ họ tên)','i')],A.CENTER,60,size=11,cell=c)
    para([('Nguyễn Văn Lâm' if ben.endswith('A') else 'Nguyễn Minh Trang','b')],A.CENTER,0,cell=c)
nosplit(tb)
d.save(sys.argv[1])
