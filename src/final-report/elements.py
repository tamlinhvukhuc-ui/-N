import re
import json,re,sys
B=json.load(open(sys.argv[1]))
BUL=re.compile(r'^\s*([●•\-–+○■▪✓❖◆➢►\*])\s+')
HEAD=re.compile(r'^(\d+(?:\.\d+){1,3})\.?\s+(\S.*)$')
CHAP=re.compile(r'^(CHƯƠNG|Chương)\s*0?(\d)\s*:\s*(.*)$')
CAP=re.compile(r'^(Hình|Bảng)\s+(\d+(?:\.\d+)?)\.?\s')
def lvl(x):
    return 0 if x<100 else 1 if x<135 else 2 if x<170 else 3
els=[]; cur=None; prev=None
def close():
    global cur
    if cur: els.append(cur); cur=None
for b in B:
    if b['kind']=='table':
        close()
        rows=[[ (c or '').strip() for c in r] for r in b['rows']]
        if els and els[-1]['t']=='table' and els[-1]['page']==b['page']-1 and len(els[-1]['rows'][0])==len(rows[0]) and (b['top']<90 or (rows and rows[0]==els[-1]['rows'][0]) or b['top']<130):
            if rows and rows[0]==els[-1]['rows'][0]: rows=rows[1:]
            if rows and els[-1]['rows'] and not rows[0][0] and any(c for c in rows[0]):
                last=els[-1]['rows'][-1]
                cont=any(c and (re.match(r'[a-zà-ỹđ0-9(]',c) ) for c in rows[0][1:]) or any(lc and c and not re.search(r'[.:!?;)”"]$',lc) for lc,c in zip(last,rows[0]))
                if last[0]:
                    els[-1]['rows'][-1]=[(lc+'\n'+c).strip() if c else lc for lc,c in zip(last,rows[0])]
                    rows=rows[1:]
            els[-1]['rows']+=rows; els[-1]['page']=b['page']
        else:
            els.append(dict(t='table',rows=rows,page=b['page'],bbox=b['bbox']))
        prev=b; continue
    if b['kind']=='image':
        close(); els.append(dict(t='image',file=b['file'],w=b['w'],page=b['page'])); prev=b; continue
    txt=b['text'].strip()
    if not txt: continue
    x=b['x0']
    m=CHAP.match(txt)
    if m and x<80 and len(txt)<120:
        close(); els.append(dict(t='chapter',num=int(m.group(2)),title=m.group(3),page=b['page'],bold=b['bold'])); prev=b; continue
    m=HEAD.match(txt)
    if m and x<80 and len(txt)<130 and not re.match(r'^\d+\.\d{3}',txt) and (m.group(2)[0].isupper() or m.group(2)[0] in '"“\'' or (m.group(2)[0].isdigit() and len(txt)<40)):
        close(); cur=dict(t='head',num=m.group(1),title=m.group(2),page=b['page'],bold=b['bold'],last=b); prev=b; continue
    if CAP.match(txt) and (b['bold']>0.5 or b['ital']>0.5 or x>100):
        close(); cur=dict(t='cap',text=txt,page=b['page'],last=b); prev=b; continue
    mb=BUL.match(txt)
    gap = (b['top']-prev['bottom']) if (prev and prev['kind']=='line' and prev['page']==b['page']) else None
    if cur and not mb and cur['t'] in ('head','cap'):
        # continuation of wrapped heading/caption
        def unbal(t): return t.count('(')>t.count(')') or t.count('“')>t.count('”') or t.endswith((' Hà','&'))
        if gap is not None and gap<12 and ((cur['t']=='cap' and b['x0']>95 and (b['ital']>0.5 or b['bold']>0.5)) or (cur['t']=='head' and unbal(cur['title']))):
            if cur['t']=='head': cur['title']+=' '+txt
            else: cur['text']+=' '+txt
            cur['last']=b; prev=b; continue
        close()
    if mb:
        close(); cur=dict(t='bul',lvl=lvl(x),text=BUL.sub('',txt),bold=b['bold']>0.8,ital=b['ital']>0.8,page=b['page'],last=b); prev=b; continue
    if cur and cur['t'] in ('para','bul'):
        same_page = cur['last']['page']==b['page']
        cont=False
        if same_page and gap is not None and gap<12: cont=True
        if not same_page and prev is cur['last'] and not re.search(r'[.:!?;”"]$',cur['text']) and b['top']<100: cont=True
        if cont:
            cur['text']+=' '+txt; cur['last']=b
            cur['bold']=cur['bold'] and b['bold']>0.8
            prev=b; continue
    close(); cur=dict(t='para',text=txt,bold=b['bold']>0.8,ital=b['ital']>0.8,x=x,page=b['page'],last=b); prev=b
close()
for e in els: e.pop('last',None)
json.dump(els,open(sys.argv[2],'w'),ensure_ascii=False)
import collections
print(collections.Counter(e['t'] for e in els))
for e in els:
    if e['t'] in('chapter','head'): print(e['page'],e['t'],e.get('num'),(e.get('title') or '')[:80])
