# Giấy xác nhận (theo form Approval Sheet) của Công ty Cổ phần DL Media Group
# Dùng: python3 src/giay-nhan-xet/xac_nhan.py docs/giay-nhan-xet/GIAY-XAC-NHAN-DL-MEDIA.docx
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as V
import os
LOGO=os.path.join(os.path.dirname(__file__),'../../docs/giay-nhan-xet/img/logo-dl-media.png')
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

TEN='TAM LINH VŨ KHÚC – Chiến dịch truyền thông tôn vinh nghệ thuật Lân, Sư, Rồng'
d=Document()
s=d.sections[0]; s.page_height=Cm(29.7); s.page_width=Cm(21)
s.top_margin=Cm(1.5); s.bottom_margin=Cm(1.5); s.left_margin=Cm(3); s.right_margin=Cm(2)
st=d.styles['Normal']; st.font.name='Times New Roman'; st.font.size=Pt(13)
st.element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman')
st.paragraph_format.line_spacing=1.15

def para(parts,align=A.JUSTIFY,after=8,before=0,size=None,cell=None):
    p=(cell.add_paragraph() if cell else d.add_paragraph())
    p.alignment=align; p.paragraph_format.space_after=Pt(after); p.paragraph_format.space_before=Pt(before)
    if isinstance(parts,str): parts=[(parts,'')]
    for t,f in parts:
        r=p.add_run(t); r.bold='b' in f; r.italic='i' in f
        if size: r.font.size=Pt(size)
    return p

def rule(p):
    pPr=p._p.get_or_add_pPr(); b=OxmlElement('w:pBdr'); e=OxmlElement('w:bottom')
    for k,v in (('val','single'),('sz','8'),('space','4'),('color','000000')): e.set(qn('w:'+k),v)
    b.append(e); pPr.append(b)

hd=d.add_table(rows=1,cols=2); hd.autofit=False
for col,c,w in zip(hd.columns,hd.rows[0].cells,(Cm(3.0),Cm(13.0))): col.width=w; c.width=w; c.vertical_alignment=V.CENTER
c=hd.rows[0].cells[0]; c.paragraphs[0].add_run().add_picture(LOGO,width=Cm(2.5))
c=hd.rows[0].cells[1]; c._tc.remove(c.paragraphs[0]._p)
para([('CÔNG TY CỔ PHẦN DL MEDIA GROUP','b')],A.LEFT,0,size=13,cell=c)
rule(para('',A.LEFT,6,size=4))
para([('GIẤY XÁC NHẬN','b')],A.CENTER,14,size=18)
para([('Tên dự án: ','b'),(TEN,'b')],A.LEFT,12)
para([('Văn bản này xác nhận rằng chúng tôi đã xem xét nội dung báo cáo dự án tốt nghiệp ',''),('"'+TEN+'"','b'),(' do nhóm sinh viên GRA497_G23, Trường Đại học FPT thực hiện.','')])
para('Trong suốt quá trình thực hiện dự án, nhóm sinh viên đã chủ động tham gia và đóng góp ở tất cả các giai đoạn chính, bao gồm nghiên cứu, hoạch định chiến lược truyền thông, phát triển nội dung và triển khai chiến dịch. Dự án có nền tảng nghiên cứu vững chắc, chiến lược truyền thông được xây dựng mạch lạc và cách tiếp cận sáng tạo, lấy những người làm nghề – vận động viên, huấn luyện viên và nghệ nhân chế tác – làm trung tâm của câu chuyện về nghệ thuật Lân Sư Rồng.')
para('Chiến dịch truyền thông hướng tới việc tôn vinh những người đứng sau mỗi màn trình diễn Lân Sư Rồng, đồng thời tạo cầu nối để công chúng trẻ được tìm hiểu, trải nghiệm và đồng hành cùng bộ môn, tiêu biểu là "Thiên Linh Tranh Vũ" Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026. Nhóm đã thể hiện tính chuyên nghiệp, sự sáng tạo và tinh thần chủ động trong suốt quá trình triển khai.')
para('Chúng tôi xác nhận rằng các dữ liệu, hình ảnh và thông tin liên quan đến sự đồng hành của Công ty Cổ phần DL Media Group được trình bày trong báo cáo phản ánh đúng quá trình tham gia thực tế của nhóm sinh viên.')
p=para([('Công ty Cổ phần DL Media Group','b'),(' chính thức chấp thuận việc sử dụng báo cáo này cho mục đích học thuật và giáo dục. Văn bản này thể hiện sự ghi nhận của chúng tôi đối với tính xác thực, minh bạch và giá trị thực tiễn của dự án.','')],after=18)
rule(p)

tb=d.add_table(rows=1,cols=2); tb.autofit=False
for i,w in enumerate([Cm(8.5),Cm(7.5)]):
    for c in tb.columns[i].cells: c.width=w
L,R=tb.rows[0].cells
para([('Thành viên nhóm GRA497_G23','b')],A.LEFT,4,before=6,cell=L)
for n in ['Nguyễn Minh Trang – HS194079','Lê Hải Ngân – HS190636','Ngô Bảo Ngân – HS194036','Trần Xuân Triển – HS190358']:
    para(n,A.LEFT,2,cell=L)
para([('Giảng viên hướng dẫn','b')],A.LEFT,4,before=12,cell=L)
para('ThS. Hoàng Mai Anh',A.LEFT,2,cell=L)
para('ThS. Nguyễn Thu Thủy Tiên',A.LEFT,2,cell=L)
para([('Hà Nội, ngày ..... tháng 12 năm 2026','i')],A.CENTER,4,before=6,cell=R)
para([('Đại diện Công ty Cổ phần DL Media Group','b')],A.CENTER,0,cell=R)
para([('(Ký, ghi rõ họ tên và đóng dấu)','i')],A.CENTER,60,size=11,cell=R)
para([('GIÁM ĐỐC','b')],A.CENTER,0,cell=R)
para([('Nguyễn Văn Lâm','b')],A.CENTER,0,cell=R)
for c in (L,R): c.paragraphs[0]._p.getparent().remove(c.paragraphs[0]._p)
d.save(sys.argv[1])
