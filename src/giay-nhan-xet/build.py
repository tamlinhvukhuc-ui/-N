# Giấy nhận xét dự án Tam Linh Vũ Khúc – Công ty Cổ phần DL Media Group
# Dùng: python3 src/giay-nhan-xet/build.py docs/giay-nhan-xet/GIAY-NHAN-XET-DL-MEDIA.docx
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as V
import os
LOGO=os.path.join(os.path.dirname(__file__),'../../docs/giay-nhan-xet/img/logo-dl-media.png')
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

T='"Thiên Linh Tranh Vũ" Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
d=Document()
s=d.sections[0]; s.page_height=Cm(29.7); s.page_width=Cm(21)
s.top_margin=Cm(2); s.bottom_margin=Cm(2); s.left_margin=Cm(3); s.right_margin=Cm(2)
st=d.styles['Normal']; st.font.name='Times New Roman'; st.font.size=Pt(13)
st.element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman')
st.paragraph_format.space_after=Pt(6); st.paragraph_format.line_spacing=1.2

def para(parts,align=A.JUSTIFY,after=6,before=0,size=None,cell=None):
    p=(cell.add_paragraph() if cell else d.add_paragraph())
    p.alignment=align; p.paragraph_format.space_after=Pt(after); p.paragraph_format.space_before=Pt(before)
    if isinstance(parts,str): parts=[(parts,'')]
    for t,f in parts:
        r=p.add_run(t); r.bold='b' in f; r.italic='i' in f; r.underline='u' in f
        if size: r.font.size=Pt(size)
    return p

hd=d.add_table(rows=1,cols=2); hd.autofit=False
for col,c,w in zip(hd.columns,hd.rows[0].cells,(Cm(6.2),Cm(9.8))): col.width=w; c.width=w; c.vertical_alignment=V.CENTER
c=hd.rows[0].cells[0]; c.paragraphs[0].alignment=A.CENTER; c.paragraphs[0].add_run().add_picture(LOGO,width=Cm(2.4))
para([('CÔNG TY CỔ PHẦN','b')],A.CENTER,0,size=11,cell=c)
para([('DL MEDIA GROUP','b')],A.CENTER,0,size=11,cell=c)
c=hd.rows[0].cells[1]; c._tc.remove(c.paragraphs[0]._p)
para([('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM','b')],A.CENTER,0,size=12,cell=c)
para([('Độc lập – Tự do – Hạnh phúc','bu')],A.CENTER,0,cell=c)
d.add_paragraph().paragraph_format.space_after=Pt(6)
para([('Hà Nội, ngày ..... tháng 12 năm 2026','i')],A.RIGHT,18)
para([('GIẤY NHẬN XÉT','b')],A.CENTER,2,size=16)
para([('Về dự án "TAM LINH VŨ KHÚC"','b')],A.CENTER,18)
para([('Kính gửi: ','b'),('Hội đồng Bảo vệ Khóa luận tốt nghiệp','')],A.LEFT,0)
para('Ngành Công nghệ Truyền thông – Bộ môn Truyền thông Đa phương tiện – Trường Đại học FPT cơ sở Hà Nội',A.LEFT,12)
para([('Tôi là: ',''),('Nguyễn Văn Lâm','b')],A.LEFT,0)
para([('Chức vụ: ','b'),('Giám đốc Công ty Cổ phần DL Media Group.','')],A.LEFT,12)

para([('Trong thời gian qua, Công ty Cổ phần DL Media Group đã ',''),('đồng hành với vai trò Nhà tài trợ Bạc','b'),(' của dự án "Tam Linh Vũ Khúc" – chiến dịch truyền thông tôn vinh nghệ thuật Lân Sư Rồng do nhóm sinh viên GRA497_G23, Ngành Công nghệ Truyền thông – Bộ môn Truyền thông Đa phương tiện – Trường Đại học FPT cơ sở Hà Nội thực hiện.','')])
para([('Dự án để lại cho tôi nhiều ấn tượng tích cực, đặc biệt ở ',''),('góc nhìn hướng về người làm nghề, sự nghiêm túc trong nghiên cứu và tinh thần dấn thân','b'),('. Thay vì chỉ giới thiệu những màn trình diễn rực rỡ ngày lễ hội, nhóm sinh viên chọn kể câu chuyện của vận động viên, huấn luyện viên và nghệ nhân chế tác phía sau mỗi màn trình diễn Lân Sư Rồng, xoay quanh thông điệp "Chạm Tam Linh, Vinh Tâm Sức".','')])
para([('Điểm đáng ghi nhận của dự án Tam Linh Vũ Khúc là cách các bạn trẻ ',''),('kết hợp truyền thông số với trải nghiệm trực tiếp','b'),(', qua đó tạo cơ hội để công chúng trẻ đến gần hơn với bộ môn và với những người đang ngày đêm giữ lửa cho bộ môn.','')])
para([('Trong quá trình triển khai, dự án đã xây dựng một hệ thống hoạt động đa dạng và có tính liên kết, bao gồm: kênh ',''),('Facebook và TikTok','b'),(' "Tam Linh Vũ Khúc" với chuỗi nội dung kiến thức ',''),('"Tam Linh Khí Fact"','b'),('; phim tài liệu ',''),('"Tam Linh Bách Luyện"','b'),(' thực hiện cùng nghệ nhân chế tác đầu Lân của MPM Store và Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội; booth ',''),('"Tam Linh Kỳ Nguyện"','b'),(' thu về 500 lời chúc của sinh viên, giảng viên được in lên cờ trao tặng các đoàn; và ',''),(T,'b'),(', diễn ra ngày 21–22/11/2026 tại tòa Omega Hub, Trường Đại học FPT Hà Nội, quy tụ 19 đoàn với 245 vận động viên, do Hội đồng 15 trọng tài có chứng nhận trọng tài quốc gia điều hành.','')])
para([('Với tư cách đại diện nhà tài trợ trực tiếp tham dự giải đấu, tôi đánh giá cao ',''),('tinh thần trách nhiệm, sự chủ động và khả năng phối hợp chuyên nghiệp','b'),(' của nhóm sinh viên, từ khâu trao đổi hồ sơ tài trợ đến công tác tổ chức tại giải, trong bối cảnh phải phối hợp cùng nhiều bên liên quan và điều chỉnh lịch tổ chức nhiều lần. Tam Linh Vũ Khúc không chỉ là một sản phẩm học thuật, mà còn cho thấy tiềm năng trở thành một sân chơi thường niên có giá trị thực tiễn cho cộng đồng Lân Sư Rồng.','')])
para('Tôi tin rằng dự án Tam Linh Vũ Khúc là một nỗ lực đáng trân trọng của thế hệ trẻ trong việc tôn vinh những người làm nghề và giữ gìn nghệ thuật truyền thống bằng tư duy mới. Xin gửi lời chúc mừng tới nhóm thực hiện và chúc các bạn tiếp tục giữ vững nhiệt huyết trên con đường sáng tạo và cống hiến cho văn hóa, nghệ thuật nước nhà.')

d.add_paragraph().paragraph_format.space_after=Pt(6)
tb=d.add_table(rows=1,cols=2); tb.autofit=False
for i,w in enumerate([Cm(8.5),Cm(7.5)]):
    for c in tb.columns[i].cells: c.width=w
L,R=tb.rows[0].cells
L.paragraphs[0].text=''
para([('Thành viên nhóm GRA497_G23','b')],A.LEFT,2,cell=L)
for n in ['Nguyễn Minh Trang – HS194079','Lê Hải Ngân – HS190636','Ngô Bảo Ngân – HS194036','Trần Xuân Triển – HS190358']:
    para(n,A.LEFT,0,cell=L)
para([('Giảng viên hướng dẫn','b')],A.LEFT,2,before=14,cell=L)
para('ThS. Hoàng Mai Anh',A.LEFT,0,cell=L); para('ThS. Nguyễn Thu Thủy Tiên',A.LEFT,0,cell=L)
R.paragraphs[0].text=''
para([('Hà Nội, ngày ..... tháng 12 năm 2026','i')],A.CENTER,2,cell=R)
para([('Người nhận xét','b')],A.CENTER,0,cell=R)
para([('(Ký, ghi rõ họ tên và đóng dấu)','i')],A.CENTER,60,size=11,cell=R)
para([('GIÁM ĐỐC','b')],A.CENTER,0,cell=R)
para([('Nguyễn Văn Lâm','b')],A.CENTER,0,cell=R)
L.paragraphs[0]._p.getparent().remove(L.paragraphs[0]._p); R.paragraphs[0]._p.getparent().remove(R.paragraphs[0]._p)
d.save(sys.argv[1])
