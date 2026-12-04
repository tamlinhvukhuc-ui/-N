import json,re,collections
def load(path='els.json'):
    E=json.load(open(path))
    secs=collections.OrderedDict(); key=None; titles={}
    for e in E:
        if e['t']=='chapter':
            key=f"C{e['num']}"; secs.setdefault(key,[]); titles[key]=e['title']; continue
        if e['t']=='head':
            key=e['num']; 
            if key in secs: key=key+'b'
            secs[key]=[]; titles[key]=e['title']; continue
        if e['t']=='para' and re.match(r'^(KẾT LUẬN CHƯƠNG|Kết luận chương)',e['text']):
            key='KL'+key.split('.')[0].lstrip('C'); secs[key]=[e]; titles[key]=e['text'][:40]; continue
        secs[key].append(e)
    return secs,titles
if __name__=='__main__':
    s,t=load()
    for k,v in s.items(): print(k, len(v), (t.get(k) or '')[:60], v[0]['page'] if v else '')
