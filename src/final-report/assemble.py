import re, sys, os, shutil, copy
from collections import OrderedDict
import sections, render
from spec import SPEC
OUT=sys.argv[1]
os.makedirs(OUT+'/img',exist_ok=True)
S,T=sections.load()
FM=sys.argv[2] if len(sys.argv)>2 else os.path.join(os.path.dirname(os.path.abspath(__file__)),'fm')
def fm(n): return open(f'{FM}/{n}.md').read().strip()
used=OrderedDict()
# ---- dọn nội dung trước khi ghép
def clean(k,els):
    els=copy.deepcopy(els)
    for e in els:
        if e.get('text'):
            e['text']=re.sub(r'\s*(Kết quả khảo sát định lượng|Kết quả phỏng vấn định tính)\s*$','',e['text'])
            e['text']=re.sub(r'\s*Mình soạn phần 4\.7\.3\.3 đến 4\.9.*$','',e['text'])
    if k in('KL2','KL4') and els and re.match(r'KẾT LUẬN CHƯƠNG',els[0].get('text','')): els=els[1:]
    if k=='KL3': els[0]['text']=re.sub(r'^KẾT LUẬN CHƯƠNG 3:\s*','',els[0]['text'])
    if k=='KL4':
        for e in els:
            if e.get('text'): e['text']=e['text'].replace('Chương 4 đã trình bày','Chương III đã trình bày')
    return els
# ---- dựng danh sách khối
blocks=[]   # (kind, payload)
newnum={}   # khóa cũ -> số mục mới gần nhất
cur2=cur3=None
for i,it in enumerate(SPEC):
    kind=it[0]
    if kind=='h1': blocks.append(('h',1,it[1])); cur2=cur3=None
    elif kind=='h2': blocks.append(('h',2,f'{it[1]} {it[2]}')); cur2=it[1]; cur3=None
    elif kind=='h3': blocks.append(('h',3,f'{it[1]} {it[2]}')); cur3=it[1]
    elif kind=='md': blocks.append(('md',fm(it[1])))
    elif kind=='skip':
        for k in it[1:]: assert k in S,k; used.setdefault(k,[]).append(None)
    elif kind in('sec','sub'):
        k=it[1]; assert k in S,k
        sl=None; title=None
        for x in it[2:]:
            if isinstance(x,slice): sl=x
            elif isinstance(x,str): title=x
        els=S[k][sl] if sl else S[k]
        used.setdefault(k,[]).append(sl)
        newnum.setdefault(k,cur3 or cur2)
        els=clean(k,els)
        nxt=SPEC[i+1] if i+1<len(SPEC) else ('',)
        if kind=='sub' and (els or nxt[0]=='md'):
            blocks.append(('h',4,title or T.get(k) or k))
        if els: blocks.append(('els',els))
used['7.9']=[None]; used['C1']=[None]
missing=[k for k in S if k not in used]
assert not missing, missing
# ---- đánh số lại hình/bảng
def caption_md(e):
    style='Chú thích hình' if e['typ']=='Hình' else 'Chú thích bảng'
    return f'::: {{custom-style="{style}"}}\n{render.esc(e["text"])}\n:::'
CAPRE=re.compile(r'^\s*\*?\s*(Hình|Bảng)\s*(\\?\[X\\?\]|\d+\.(?:\d+|x))\s*[.:]\s*',re.I)
cnt={'Hình':0,'Bảng':0}; capmap={}; caps={'Hình':[],'Bảng':[]}
PH=re.compile(r'<<(Hình|Bảng)\|([^>]+)>>')
for bi,b in enumerate(blocks):
    if b[0]=='md':
        def ph(m):
            typ=m.group(1); cnt[typ]+=1
            return '\x00CAP'+typ+'\x01'+f'{typ} {cnt[typ]}. {m.group(2)}'+'\x02'
        blocks[bi]=('md',PH.sub(ph,b[1])); continue
    if b[0]!='els': continue
    els=b[1]; out=[]
    for e in els:
        txt=e.get('text','')
        if e['t'] in('cap','para') and CAPRE.match(txt):
            m=CAPRE.match(txt); typ=m.group(1).capitalize(); old=m.group(2)
            cnt[typ]+=1; n=cnt[typ]
            if re.fullmatch(r'\d+\.\d+',old): capmap.setdefault((typ,old),[]).append(n)
            rest=txt[m.end():].strip()
            e={'t':'capx','typ':typ,'text':f'{typ} {n}. {rest}'}
        elif out and out[-1]['t']=='capx' and e['t']=='para' and not re.search(r'[.!?:”"]$',out[-1]['text']) and len(txt)<200:
            out[-1]['text']+=' '+txt; continue
        out.append(e)
    b[1][:]=out
CAPPH=re.compile('\x00CAP(Hình|Bảng)\x01([^\x02]*)\x02')
for bi,b in enumerate(blocks):
    if b[0]=='els':
        for e in b[1]:
            if e['t']=='capx': caps[e['typ']].append(e['text'])
    elif b[0]=='md':
        def cp(m):
            caps[m.group(1)].append(m.group(2))
            return caption_md({'typ':m.group(1),'text':m.group(2)})
        blocks[bi]=('md',CAPPH.sub(cp,b[1]))
# ---- tham chiếu trong chữ
def fixref(s):
    def rb(m):
        typ=m.group(1); old=m.group(2); l=capmap.get((typ,old))
        return f'{typ} {l[0]}' if l and len(l)==1 else m.group(0)
    s=re.sub(r'\b(Hình|Bảng) (\d+\.\d+)\b',rb,s)
    def rm(m):
        o=m.group(2).split('.')
        while o:
            k='.'.join(o)
            if k in newnum and newnum[k]: return m.group(1)+' '+newnum[k]
            o=o[:-1]
        return m.group(0)
    s=re.sub(r'\b(mục|Mục) (\d+(?:\.\d+)+)\b',rm,s)
    return s
# ---- xuất markdown
md=[]
def emit_els(els):
    parts=[]; buf=[]
    for e in els:
        if e['t']=='capx':
            if buf: parts.append(render.join(buf)); buf=[]
            parts.append(caption_md(e))
        else:
            if e['t']=='image':
                fn=os.path.basename(e['file']); shutil.copy(e['file'],f'{OUT}/img/{fn}')
                e=dict(e,file='img/'+fn)
            if e.get('text'): e=dict(e,text=fixref(e['text']))
            if e['t']=='table': e=dict(e,rows=[[fixref(c) for c in r] for r in e['rows']])
            buf.append(e)
    if buf: parts.append(render.join(buf))
    return '\n\n'.join(p for p in parts if p.strip())
for b in blocks:
    if b[0]=='h': md.append('#'*b[1]+' '+b[2])
    elif b[0]=='md': md.append(b[1])
    else: md.append(emit_els(b[1]))
body='\n\n'.join(md)
body=body.replace('../img2/','img/')
import fixes
body=fixes.apply(body)
# ---- từ viết tắt
ACR=[('AIDA','Attention – Interest – Desire – Action (Chú ý – Quan tâm – Mong muốn – Hành động)'),('AISAS','Attention – Interest – Search – Action – Share'),
('BTC','Ban Tổ chức'),('CLB','Câu lạc bộ'),('ELM','Elaboration Likelihood Model (Mô hình Xác suất Suy ngẫm)'),('FCOC','FPTU Cóc Gia Đường Club'),
('GĐ','Giai đoạn'),('HLV','Huấn luyện viên'),('KOL','Key Opinion Leader (Người có ảnh hưởng)'),('KPI','Key Performance Indicator (Chỉ số đo lường hiệu quả)'),
('KV','Key Visual (Hình ảnh chủ đạo)'),('LSR','Lân Sư Rồng'),('MC','Người dẫn chương trình'),('O2O','Online to Offline (Kết hợp trực tuyến và trực tiếp)'),
('PDP','Chương trình Phát triển Cá nhân, Trường Đại học FPT'),('PESTEL','Political – Economic – Social – Technological – Environmental – Legal'),('POV','Point of View (Góc nhìn thứ nhất)'),
('SMART','Specific – Measurable – Achievable – Relevant – Time-bound'),('STP','Segmentation – Targeting – Positioning (Phân khúc – Mục tiêu – Định vị)'),
('SWOT','Strengths – Weaknesses – Opportunities – Threats'),('THPT','Trung học phổ thông'),('TNCN','Thu nhập cá nhân'),('TPB','Theory of Planned Behavior (Thuyết Hành vi Dự định)'),
('TP.HCM','Thành phố Hồ Chí Minh'),('U&G','Uses and Gratifications (Sử dụng và Thỏa mãn)'),('UGC','User-Generated Content (Nội dung do người dùng tạo)'),
('VAT','Thuế giá trị gia tăng'),('VĐV','Vận động viên'),('VJ','Video Jockey (Người dẫn trong video)'),('VNĐ','Việt Nam đồng'),('WOM','Word of Mouth (Truyền miệng)')]
acr=[(a,b) for a,b in ACR if re.search(r'(?<![\wĐđ])'+re.escape(a)+r'(?![\wĐđ])',body)]
PB='```{=openxml}\n<w:p><w:r><w:br w:type="page"/></w:r></w:p>\n```'
def field(instr,title):
    return (f'# {title}\n\n```{{=openxml}}\n<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>[Mở bằng Word, bấm chuột phải vào đây và chọn Update Field để hiện danh mục]</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>\n```')
def listing(title,items):
    return f'# {title}\n\n'+'\n'.join(f'- {render.esc(x)}' for x in items) if items else f'# {title}\n\n(Không có)'
front=[fm('dau_bia'),PB,'::: {custom-style="Bìa"}\n \n:::',PB,fm('dau_xacnhan'),fm('dau_tomtat'),fm('dau_camon'),
 field('TOC \\o "1-2" \\h \\z \\u','MỤC LỤC'),
 field('TOC \\h \\z \\t "Chú thích hình,1"','DANH MỤC HÌNH'),
 field('TOC \\h \\z \\t "Chú thích bảng,1"','DANH MỤC BẢNG'),
 '# DANH MỤC TỪ VIẾT TẮT\n\n| Từ viết tắt | Nghĩa |\n|---|---|\n'+'\n'.join(f'| {render.esc(a)} | {b} |' for a,b in acr)]
end=[fm('cuoi_tltk'),fm('cuoi_phuluc')]
full='\n\n'.join(front)+'\n\n'+body+'\n\n'+'\n\n'.join(end)+'\n'
# ---- tham chiếu theo tên trong phần viết mới: [[Bảng|đầu chú thích]]
def rref(m):
    typ,pre=m.group(1),m.group(2)
    hits=re.findall(r'^'+typ+r' (\d+)\. '+re.escape(pre),full,flags=re.M)
    assert len(hits)==1,(typ,pre,hits)
    return f'{typ} {hits[0]}'
full=re.sub(r'\[\[(Bảng|Hình)\|([^\]]+)\]\]',rref,full)
import tengiai
full=tengiai.apply(full)
open(f'{OUT}/final-report-tam-linh-vu-khuc.md','w').write(full)
print('Hình',cnt['Hình'],'Bảng',cnt['Bảng'],'viết tắt',len(acr))
print('ref Bảng/Hình chưa đổi:',sorted(set(re.findall(r'(?:Hình|Bảng) \d+\.\d+',body)))[:30])
print('mục chưa đổi:',sorted(set(re.findall(r'(?:mục|Mục) \d+\.\d+\.\d+(?:\.\d+)?',body))))
