# Bản tiếng Anh từng chương: md nguồn (có {T} và bảng ::: grid) -> md pandoc -> docx
# Dùng: python3 src/ban-tieng-anh/build.py docs/final-report/ban-tieng-anh/chuong-02.md out.md
import re,sys,textwrap
T='"Thiên Linh Tranh Vũ" Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
s=open(sys.argv[1]).read().replace('{T}',T)
def grid(m):
    widths=[int(x) for x in m.group(1).split(',')]
    lines=[l for l in m.group(2).strip().split('\n') if l.strip()]
    head=[c.strip() for c in lines[0].split(' || ')]; rows=[[c.strip() for c in l.split(' || ')] for l in lines[2:]]
    def cell(txt,w):
        out=[]
        for i,p in enumerate(txt.split(' ¶ ')):
            if i: out.append('')
            out+=textwrap.wrap(p,w) or ['']
        return out
    sep=lambda ch:'+'+'+'.join(ch*(w+2) for w in widths)+'+'
    def row(cells):
        cs=[cell(c,w) for c,w in zip(cells,widths)]; h=max(len(c) for c in cs)
        return '\n'.join('| '+' | '.join((c[i] if i<len(c) else '').ljust(w) for c,w in zip(cs,widths))+' |' for i in range(h))
    out=[sep('-'),row(head),sep('='),]
    for r in rows: out+=[row(r),sep('-')]
    return '\n'.join(out)
s=re.sub(r'^::: grid ([\d,]+)\n(.*?)\n:::$',grid,s,flags=re.M|re.S)
open(sys.argv[2],'w').write(s)
