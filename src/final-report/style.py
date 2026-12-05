import sys
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_BREAK, WD_ALIGN_PARAGRAPH
from docx.enum.text import WD_LINE_SPACING
src,dst=sys.argv[1],sys.argv[2]
doc=Document(src)
RED='711717'
BLACK='000000'
FONT='Times New Roman'
def setfont(style,size=None,color=None,bold=None):
    style.font.name=FONT
    rpr=style.element.get_or_add_rPr()
    rf=rpr.find(qn('w:rFonts'))
    if rf is None:
        rf=OxmlElement('w:rFonts'); rpr.append(rf)
    for a in ('w:ascii','w:hAnsi','w:cs','w:eastAsia'): rf.set(qn(a),FONT)
    for a in ('w:asciiTheme','w:hAnsiTheme','w:cstheme','w:eastAsiaTheme'):
        if rf.get(qn(a)) is not None: del rf.attrib[qn(a)]
    if size: style.font.size=Pt(size)
    if color: style.font.color.rgb=RGBColor.from_string(color)
    if bold is not None: style.font.bold=bold
for s in doc.styles:
    if s.type==1:
        try: setfont(s)
        except Exception: pass
bynm={s.name.lower():s for s in doc.styles}
for name,size in [('normal',12),('body text',12),('first paragraph',12),('compact',12),('block text',12)]:
    if name in bynm:
        setfont(bynm[name],size)
        pf=bynm[name].paragraph_format
        pf.line_spacing_rule=WD_LINE_SPACING.DOUBLE; pf.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.space_before=Pt(0); pf.space_after=Pt(6)
for name,size in [('heading 1',16),('heading 2',14),('heading 3',13),('heading 4',12)]:
    if name in bynm:
        setfont(bynm[name],size,BLACK,True)
        pf=bynm[name].paragraph_format
        pf.line_spacing_rule=WD_LINE_SPACING.DOUBLE; pf.alignment=WD_ALIGN_PARAGRAPH.LEFT
        pf.space_before=Pt(12); pf.space_after=Pt(6); pf.keep_with_next=True
        if name=='heading 4': bynm[name].font.italic=True
if 'heading 1' in bynm: bynm['heading 1'].paragraph_format.page_break_before=True
for nm,al in [('bìa',WD_ALIGN_PARAGRAPH.CENTER),('chú thích hình',WD_ALIGN_PARAGRAPH.CENTER),('chú thích bảng',WD_ALIGN_PARAGRAPH.CENTER)]:
    if nm in bynm:
        st=bynm[nm]; setfont(st,13 if nm=='bìa' else 11)
        pf=st.paragraph_format; pf.alignment=al; pf.line_spacing_rule=WD_LINE_SPACING.DOUBLE if nm!='bìa' else WD_LINE_SPACING.ONE_POINT_FIVE
        pf.space_before=Pt(0); pf.space_after=Pt(6 if nm=='bìa' else 12)
        if nm!='bìa': st.font.italic=True
if 'ký tên' in bynm:
    st=bynm['ký tên']; setfont(st,12)
    st.paragraph_format.alignment=WD_ALIGN_PARAGRAPH.RIGHT; st.paragraph_format.space_after=Pt(0)
if 'image caption' in bynm: bynm['image caption'].paragraph_format.alignment=WD_ALIGN_PARAGRAPH.CENTER
for sec in doc.sections:
    sec.page_height=Cm(29.7); sec.page_width=Cm(21)
    sec.left_margin=sec.right_margin=sec.top_margin=sec.bottom_margin=Cm(2.54)
    sec.different_first_page_header_footer=True
    fp=sec.footer.paragraphs[0] if sec.footer.paragraphs else sec.footer.add_paragraph()
    fp.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=fp.add_run()
    for t,v in (('begin',None),('instr',' PAGE '),('separate',None),('t','1'),('end',None)):
        if t=='instr':
            e=OxmlElement('w:instrText'); e.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); e.text=v
        elif t=='t':
            e=OxmlElement('w:t'); e.text=v
        else:
            e=OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'),t)
        r._r.append(e)
    r.font.name=FONT; r.font.size=Pt(12)
st=doc.settings.element
uf=OxmlElement('w:updateFields'); uf.set(qn('w:val'),'true'); st.append(uf)
def borders(tbl):
    tblPr=tbl._tbl.tblPr
    b=OxmlElement('w:tblBorders')
    for e in ('top','left','bottom','right','insideH','insideV'):
        x=OxmlElement('w:'+e); x.set(qn('w:val'),'single'); x.set(qn('w:sz'),'4'); x.set(qn('w:color'),'A08A7A'); b.append(x)
    old=tblPr.find(qn('w:tblBorders'))
    if old is not None: tblPr.remove(old)
    tblPr.append(b)
    w=tblPr.find(qn('w:tblW'))
    if w is None: w=OxmlElement('w:tblW'); tblPr.append(w)
    w.set(qn('w:type'),'pct'); w.set(qn('w:w'),'5000')
def shade(cell,color):
    tcPr=cell._tc.get_or_add_tcPr()
    sh=OxmlElement('w:shd'); sh.set(qn('w:val'),'clear'); sh.set(qn('w:color'),'auto'); sh.set(qn('w:fill'),color); tcPr.append(sh)
def fix_breaks(par):
    for r in list(par.runs):
        if '⏎' in r.text:
            parts=r.text.split('⏎')
            r.text=parts[0]
            last=r
            for p in parts[1:]:
                nr=par.add_run() ; nr._r.getparent().remove(nr._r)
                import copy
                new=copy.deepcopy(r._r)
                for t in new.findall(qn('w:t')): new.remove(t)
                br=OxmlElement('w:br'); new.append(br)
                t=OxmlElement('w:t'); t.text=p; t.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); new.append(t)
                last._r.addnext(new); 
                class W: pass
                w=W(); w._r=new; last=w
for tbl in doc.tables:
    borders(tbl)
    for i,row in enumerate(tbl.rows):
        for c in row.cells:
            if i==0:
                shade(c,'D9D9D9')
            for p in c.paragraphs:
                fix_breaks(p)
                p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(2)
                p.paragraph_format.line_spacing_rule=WD_LINE_SPACING.SINGLE; p.paragraph_format.alignment=WD_ALIGN_PARAGRAPH.LEFT
                for r in p.runs:
                    r.font.size=Pt(11)
                    if i==0:
                        r.font.bold=True; r.font.color.rgb=RGBColor(0,0,0)
for p in doc.paragraphs: fix_breaks(p)
doc.save(dst)
