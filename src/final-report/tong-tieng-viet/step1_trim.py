import docx, sys, copy
from docx.oxml.ns import qn
src, out = sys.argv[1], sys.argv[2]
d=docx.Document(src)
body=d.element.body
els=list(body.iterchildren())
keep=set()
for a,b in [(0,245),(291,416),(540,875),(1194,1510),(1811,2108),(2385,2721)]:
    keep.update(range(a,b+1))
for i,el in enumerate(els):
    if el.tag==qn('w:sectPr'): continue
    if i not in keep: body.remove(el)
d.save(out)
