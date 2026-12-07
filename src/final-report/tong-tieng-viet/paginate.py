import sys, json, re, pdfplumber
pdf, ent, out = sys.argv[1:4]
entries = json.load(open(ent))
def norm(s):
    s = re.sub(r'\.{4,}\s*\d*', ' ', s)
    return re.sub(r'[\s"“”\'‘’]+', '', s).lower()
pages = []
with pdfplumber.open(pdf) as f:
    for pg in f.pages:
        t = pg.extract_text() or ''
        pages.append((t, norm(t), t.count('.....') >= 3))
res = []
cur = {'toc': 0, 'fig': 0, 'tab': 0}
# trang thân bài bắt đầu sau trang danh mục cuối cùng
last_list = max(i for i, p in enumerate(pages) if p[2])
miss = []
for e in entries:
    key = norm(e['t'])[:40]
    start = cur[e['k']]
    found = None
    for i in range(start, len(pages)):
        t, n, is_list = pages[i]
        if is_list:
            if e['k'] == 'toc' and e['t'].startswith('DANH MỤC') and any(l.strip() == e['t'] for l in t.splitlines()):
                found = i; break
            continue
        if key in n:
            found = i; break
    if found is None:
        miss.append(e['t']); res.append(None)
    else:
        res.append(found + 1); cur[e['k']] = found
json.dump(res, open(out, 'w'))
print('pages', len(pages), 'last_list', last_list + 1, 'miss', len(miss), miss[:10])
