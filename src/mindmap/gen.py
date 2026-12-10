import html
W,H=1800,900
RED='#711717'; GOLD='#D4AF37'; INK='#3b1414'; PANEL='#F7EBD3'; BG='#FFF9EE'
els=[]; svg=[]
def box(x,y,w,h,title,sub=None):
    els.append(f'<div class="panel" style="left:{x}px;top:{y}px;width:{w}px;height:{h}px"></div>')
    els.append(f'<div class="ptitle" style="left:{x}px;top:{y+16}px;width:{w}px">{title}</div>')
    if sub: els.append(f'<div class="psub" style="left:{x}px;top:{y+44}px;width:{w}px">{sub}</div>')
def item(x,y,date,text,w=170,align='center',dy=14):
    svg.append(f'<circle cx="{x}" cy="{y}" r="7" fill="{RED}" stroke="{GOLD}" stroke-width="3"/>')
    if align=='center':
        els.append(f'<div class="it" style="left:{x-w/2}px;top:{y+dy}px;width:{w}px;text-align:center"><b>{date}</b><br>{text}</div>')
    else:
        els.append(f'<div class="it" style="left:{x+18}px;top:{y-11}px;width:{w}px;text-align:left"><b>{date}</b><br>{text}</div>')
def serp(x0,x1,y1,y2,row1,row2,w=170,ext=80):
    r=(y2-y1)/2
    svg.append(f'<path d="M{x0-40},{y1} H{x1+ext} A{r},{r} 0 0 1 {x1+ext},{y2} H{x0-40}" fill="none" stroke="{RED}" stroke-width="3"/>')
    n=len(row1); step=(x1-x0)/(n-1) if n>1 else 0
    for i,(d,t) in enumerate(row1): item(x0+i*step,y1,d,t,w)
    n=len(row2); step=(x1-x0)/(n-1) if n>1 else 0
    for i,(d,t) in enumerate(row2): item(x1-i*step,y2,d,t,w)
def vline(x,y0,y1,items,label,w=300):
    els.append(f'<div class="sub" style="left:{x-150}px;top:{y0-40}px;width:300px">{label}</div>')
    svg.append(f'<line x1="{x}" y1="{y0}" x2="{x}" y2="{y1}" stroke="{RED}" stroke-width="3"/>')
    step=(y1-y0-30)/(len(items)-1)
    for i,(d,t) in enumerate(items): item(x,y0+15+i*step,d,t,w,align='left')

# OFFLINE
box(40,120,1000,420,'OFFLINE ACTIVITIES','“Tam Linh Kỳ Nguyện” booth &amp; “Thiên Linh Tranh Vũ” Championship')
serp(170,820,215,385,[
 ('26/10','“Tam Linh Kỳ Nguyện” booth<br>at the Alpha lobby'),
 ('27/10','“Tam Linh Kỳ Nguyện” booth at the Delta lobby: 500 wishes collected'),
 ('21/11','Panel of Judges meeting &amp; athlete registration check at Omega Hub')],
 [('21/11','Dress rehearsal &amp; troupes’ floor run-throughs'),
 ('22/11','Opening ceremony; souvenir &amp; “Tam Linh Kỳ Nguyện” flags presented to 19 troupes'),
 ('22/11','Lân Địa Bửu &amp; traditional dragon dance competition; results &amp; awards')],w=240,ext=85)

# OTHER
box(40,565,1000,295,'Other activities')
xs0,xs1,yo=115,965,680
svg.append(f'<line x1="{xs0-30}" y1="{yo}" x2="{xs1+30}" y2="{yo}" stroke="{RED}" stroke-width="3"/>')
oth=[('11/09','First working session with supervisors (9 sessions until 25/11)'),
 ('16/09 &amp; 24/09','Key visual revised following supervisors’ feedback'),
 ('20/10','“Tam Linh Khắc Họa” converted into “Tam Linh Kỳ Nguyện”'),
 ('01/11 → 04/11','Film premiere rescheduled'),
 ('05/12','Post-campaign survey (164 responses)'),
 ('08/12','Handover to FCOC &amp; Coach Trần Quân'),
 ('12/12','End of the official communication period')]
st=(xs1-xs0)/(len(oth)-1)
for i,(d,t) in enumerate(oth): item(xs0+i*st,yo,d,t,138)

# ONLINE
box(1070,120,690,740,'ONLINE ACTIVITIES')
serp(1160,1590,195,330,[
 ('20/09 – 28/09','Hint &amp; coming-soon series'),
 ('01/10','Project kick-off “Chạm Tam Linh, Vinh Tâm Sức”'),
 ('04/10 – 08/10','“Tam Linh Khí Fact” series'),
 ('09/10 – 20/10','“Tam Linh Khắc Họa” contest')],
 [('31/10','Official trailer'),
 ('04/11','Premiere of the film “Tam Linh Bách Luyện”'),
 ('09/11','Championship kick&#8209;off'),
 ('23/11','Final results announced')],w=138,ext=70)
vline(1105,500,790,[
 ('02/10 – 03/10','Media Ambassadors introduced'),
 ('15/10','Judge Mr. Lưu Hiểu Long announced'),
 ('16/10','Judge Mr. Hoàng Thắng announced'),
 ('19/10','Technical partner – Tứ Kỳ Troupe introduced'),
 ('15/11 – 20/11','Panel of 15 Professional Judges revealed')],'KOL',w=300)
vline(1435,500,790,[
 ('10/10 – 11/10','Media Partners introduced'),
 ('09/11','Frame Avatar &amp; sample caption shared'),
 ('09/11 – 10/11','In-class communication at Vovinam classes'),
 ('15/11 – 20/11','14 troupe self-introduction videos'),
 ('21/11 – 22/11','Spectators’ check-ins, videos &amp; livestreams')],'WOM + Earned Media + UGC',w=300)

page=f'''<!doctype html><html><head><meta charset="utf-8"><style>
body{{margin:0}} .c{{position:relative;width:{W}px;height:{H}px;background:{BG};font-family:Inter,sans-serif;color:{INK};overflow:hidden}}
.frame{{position:absolute;left:14px;top:62px;right:14px;bottom:14px;border:3px dashed {RED};border-radius:30px}}
.title{{position:absolute;top:14px;left:0;width:100%;text-align:center;font-family:'Inter Display';font-weight:900;font-size:58px;letter-spacing:2px;color:{RED};
 -webkit-text-stroke:2px {GOLD};paint-order:stroke fill;text-shadow:0 4px 0 #EAD49A}}
.title span{{background:{BG};padding:0 26px}}
.panel{{position:absolute;background:{PANEL};border-radius:34px;box-shadow:0 2px 0 #E8D3A6}}
.ptitle{{position:absolute;text-align:center;font-weight:800;font-size:20px;color:{RED};letter-spacing:.5px}}
.psub{{position:absolute;text-align:center;font-style:italic;font-size:15px}}
.sub{{position:absolute;text-align:center;font-weight:800;font-size:17px;color:{RED}}}
.it{{position:absolute;font-size:14.5px;line-height:1.3}} .it b{{color:{RED};font-size:16px}}
svg{{position:absolute;left:0;top:0}}
</style></head><body><div class="c"><div class="frame"></div><div class="title"><span>ACTUAL PROJECT PROGRESS</span></div>
{''.join(els[:0])}
{''.join(e for e in els if 'panel' in e and 'ptitle' not in e)}
<svg width="{W}" height="{H}">{''.join(svg)}</svg>
{''.join(e for e in els if not ('class="panel"' in e))}
<div style="position:absolute;right:34px;bottom:22px;font-size:12px;font-style:italic">All dates in 2026</div>
</div></body></html>'''
open('mindmap.html','w').write(page)
