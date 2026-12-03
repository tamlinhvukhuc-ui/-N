import sys
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_BREAK
src,dst=sys.argv[1],sys.argv[2]
doc=Document(src)
RED='711717'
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
for name,size in [('normal',12),('body text',12),('first paragraph',12),('compact',11)]:
    if name in bynm: setfont(bynm[name],size)
for name,size in [('heading 1',18),('heading 2',15),('heading 3',13),('heading 4',12)]:
    if name in bynm: setfont(bynm[name],size,RED,True)
for sec in doc.sections:
    sec.page_height=Cm(29.7); sec.page_width=Cm(21)
    sec.left_margin=sec.right_margin=Cm(2.2); sec.top_margin=sec.bottom_margin=Cm(2)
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
                shade(c,RED)
            for p in c.paragraphs:
                fix_breaks(p)
                p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(2)
                for r in p.runs:
                    r.font.size=Pt(10.5)
                    if i==0:
                        r.font.bold=True; r.font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
for p in doc.paragraphs: fix_breaks(p)
doc.save(dst)
