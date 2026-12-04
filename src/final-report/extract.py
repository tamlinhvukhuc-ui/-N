import pdfplumber, json, re, sys, logging
logging.disable(logging.WARNING)
SRC=sys.argv[1]; OUT=sys.argv[2]; IMG=sys.argv[3]
pdf=pdfplumber.open(SRC)
blocks=[]
def inside(o,b,pad=1):
    return o['x0']>=b[0]-pad and o['x1']<=b[2]+pad and o['top']>=b[1]-pad and o['bottom']<=b[3]+pad
for pn,p in enumerate(pdf.pages):
    items=[]
    tabs=p.find_tables()
    tb=[t.bbox for t in tabs]
    for t in tabs:
        rows=t.extract()
        items.append(dict(kind='table',top=t.bbox[1],bbox=t.bbox,rows=rows,page=pn+1))
    imgs=[]
    for k,im in enumerate(p.images):
        b=(max(0,im['x0']),max(0,im['top']),min(p.width,im['x1']),min(p.height,im['bottom']))
        if b[2]-b[0]<15 or b[3]-b[1]<15: continue
        if any(inside(dict(x0=b[0],x1=b[2],top=b[1],bottom=b[3]),t,3) for t in tb):
            # image inside a table cell: still export, attach after table
            pass
        imgs.append(b)
    # merge overlapping images
    for k,b in enumerate(imgs):
        fn=f"{IMG}/p{pn+1:03d}_{k}.png"
        try:
            p.crop(b).to_image(resolution=150).save(fn)
        except Exception as e:
            print('imgfail',pn+1,e); continue
        items.append(dict(kind='image',top=b[1],bbox=b,file=fn,page=pn+1,w=b[2]-b[0]))
    ws=p.extract_words(keep_blank_chars=True,use_text_flow=True,extra_attrs=['fontname','size'])
    lines=p.extract_text_lines(return_chars=True)
    for l in lines:
        if any(inside(l,t) for t in tb): continue
        if any(l['x0']>=b[0]-1 and l['x1']<=b[2]+1 and l['top']>=b[1]-1 and l['bottom']<=b[3]+1 for b in imgs): continue
        bold=sum(1 for c in l['chars'] if 'Bold' in c['fontname'])/max(1,len(l['chars']))
        ital=sum(1 for c in l['chars'] if 'Italic' in c['fontname'])/max(1,len(l['chars']))
        size=max(c['size'] for c in l['chars'])
        items.append(dict(kind='line',top=l['top'],bottom=l['bottom'],x0=l['x0'],x1=l['x1'],text=l['text'],bold=bold,ital=ital,size=size,page=pn+1))
    items.sort(key=lambda i:i['top'])
    blocks.extend(items)
json.dump(blocks,open(OUT,'w'),ensure_ascii=False)
print(len(blocks))
