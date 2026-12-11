RED='#711717'; GOLD='#D4AF37'; INK='#3b1414'; PANEL='#F7EBD3'; BG='#FFF9EE'
stages=[
('Hint &amp; Kick-off','Sep 20 – Oct 3',[
 'Hint posts: “Tam Linh” crossword, creatures from a poem, drum &amp; gong sounds',
 'Coming Soon video (Sep 28)',
 'Project kick-off “Chạm Tam Linh, Vinh Tâm Sức”: new avatar, cover &amp; Frame Avatar (Oct 1)',
 'Media Ambassadors intro – Parts 1 &amp; 2']),
('“Tam Linh Khí Fact”','Oct 4 – 11',[
 'The three sacred creatures',
 'The musical ensemble (Hùng âm Tam Linh)',
 'The legend of Qilin, Lion and Dragon',
 'The eye-dotting (awakening) ritual',
 'The artistic beauty of the dance',
 'Ensemble video &amp; transition to the contest (Oct 9)',
 'Media Partners intro – Parts 1 &amp; 2']),
('“Tam Linh Khắc Họa” → “Tam Linh Kỳ Nguyện”','Oct 9 – 28',[
 'Contest launch, prize structure, “checklist” album',
 'Deadline extension (Oct 14)',
 'Judging Panel: Mr. Lưu Hiểu Long, Mr. Hoàng Thắng (Oct 15–16)',
 'Format change announcement (Oct 20)',
 'Kỳ Nguyện intro &amp; venue video (Oct 25)',
 'Booth live updates, Day 1 &amp; Day 2 recaps']),
('“Tam Linh Bách Luyện” Film','Oct 19 – Nov 6',[
 'Technical partner – Tứ Kỳ Troupe; Women’s Day “steel roses”',
 'Behind-the-scenes training, routines &amp; POV cymbal videos',
 'Teaser, poster, “Open your eyes if…”, “Qilin Head or Qilin Tail?”',
 'Official trailer (Oct 31), 24-hour countdown',
 'Premiere at 20:00 (Nov 4)',
 'Short Film #1 &amp; #2']),
('Championship Build&#8209;up','Nov 8 – 20',[
 'Teaser &amp; official kick-off: poster, identity switch, Frame Avatar (Nov 9)',
 'Rules, categories &amp; venue; competition routines video',
 '7-day countdown; 15 judges &amp; 04 organizers revealed',
 '14 troupe self-introduction videos',
 'Teachers’ Day tribute (Nov 20)',
 'D-Day agenda, directions, competition order']),
('Championship Days','Nov 21 – 22',[
 'Live updates: judges meeting, athlete check, dress rehearsal',
 'Live updates: opening ceremony &amp; flag presentation',
 'Highlights of the dragon dance &amp; Lân Địa Bửu competitions']),
('Results &amp; Wrap-Up','Nov 23 – Dec 4',[
 'Final results &amp; winning troupes (Nov 23)',
 'Thank-you message; Vietnam Culture Day (Nov 24)',
 'D-Day recap albums &amp; recap video',
 'Full performances of both categories']),
]
cols=''.join(f'''<div class="col"><div class="tick"></div><div class="card"><div class="hd"><div class="h">{t}</div><div class="d">({d})</div></div><div class="rule"></div><ul>{''.join(f'<li>{b}</li>' for b in bs)}</ul></div></div>''' for t,d,bs in stages)
page=f'''<!doctype html><html><head><meta charset="utf-8"><style>
body{{margin:0;background:{BG}}}
.c{{position:relative;width:1800px;padding:28px 24px 30px;box-sizing:border-box;font-family:Inter,sans-serif;color:{INK};background:{BG}}}
.tab{{position:absolute;left:44px;top:12px;background:{RED};color:#fff;font-weight:800;font-size:19px;letter-spacing:1px;padding:9px 60px;border-radius:22px;border:3px solid {GOLD};z-index:2}}
.frame{{border:3px solid {RED};border-radius:46px;padding:64px 22px 30px;position:relative}}
.pill{{margin:0 auto;width:fit-content;background:{RED};color:#fff;text-align:center;font-weight:800;font-size:22px;line-height:1.35;padding:12px 48px;border-radius:40px;border:3px solid {GOLD}}}
.pill span{{color:{GOLD}}}
.axis{{position:relative;height:3px;background:{RED};margin:34px 0 0 -22px;width:calc(100% + 30px)}}
.axis:after{{content:'';position:absolute;right:-4px;top:-8px;border-left:16px solid {RED};border-top:9.5px solid transparent;border-bottom:9.5px solid transparent}}
.row{{display:flex;gap:18px;align-items:flex-start}}
.col{{flex:1;display:flex;flex-direction:column;align-items:center}}
.tick{{width:3px;height:34px;background:{RED}}}
.card{{width:100%;box-sizing:border-box;background:{PANEL};border:3px dashed {RED};padding:16px 14px 16px;text-align:center}}
.hd{{min-height:98px;display:flex;flex-direction:column;justify-content:center}} .h{{font-weight:800;font-size:18px;color:{RED};line-height:1.25}}
.d{{font-size:16px;margin-top:4px;font-weight:600}}
.rule{{height:3px;width:70%;background:{GOLD};margin:10px auto 10px;border-radius:2px}}
ul{{text-align:left;margin:0;padding-left:18px;font-size:14.5px;line-height:1.35}} li{{margin-bottom:5px}} li::marker{{color:{RED}}}
.note{{text-align:right;font-size:12px;font-style:italic;margin-top:12px}}
</style></head><body><div class="c" id="c"><div class="tab">FACEBOOK POST ROUTE</div><div class="frame">
<div class="pill">SOCIAL MEDIA CONTENT TIMELINE – “TAM LINH VŨ KHÚC” PROJECT<br><span>(SEP – DEC 2026 | TOTAL: 112 POSTS)</span></div>
<div class="axis"></div><div class="row">{cols}</div>
<div class="note">Source: “Tam Linh Vũ Khúc” Facebook Fanpage, 20 September – 4 December 2026</div></div></div></body></html>'''
open('fb.html','w').write(page)
