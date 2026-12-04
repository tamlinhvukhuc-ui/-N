import re
def esc(t):
    t=t.replace('\\','\\\\')
    t=re.sub(r'([*_`#<>\[\]])',r'\\\1',t)
    t=t.replace('|','\\|')
    return t
def cell(t):
    t=esc(t.strip())
    parts=[p.strip() for p in t.split('\n') if p.strip()]
    out=''
    for p in parts:
        if not out: out=p
        elif re.match(r'^([•●\-–+○■▪]|\d+[.)]\s|[a-zđ]\)\s)',p) or out.endswith(':'): out+='⏎'+p
        elif (m1:=re.search(r'\.(\d{1,2})$',out)) and (m2:=re.match(r'(\d{1,2})\b',p)) and len(m1.group(1))+len(m2.group(1))==3: out+=p
        elif re.search(r'\d\.$',out) and re.match(r'\d{3}\b',p): out+=p
        elif re.fullmatch(r'[a-z]{1,2}\)?',p) and re.search(r'[A-Za-zÀ-ỹ]$',out) and p.rstrip(')') not in ('a','o','e','u','y','ai','ao','em','ơi'): out+=p
        else: out+=' '+p
    t=out
    return t
def table_md(rows):
    rows=[r for r in rows if any(c.strip() for c in r)]
    if not rows: return ''
    n=max(len(r) for r in rows)
    rows=[r+['']*(n-len(r)) for r in rows]
    # drop fully empty columns
    keep=[j for j in range(n) if any(r[j].strip() for r in rows)]
    rows=[[r[j] for j in keep] for r in rows]
    n=len(keep)
    if n==1:
        return '\n\n'.join('> '+cell(r[0]).replace('⏎','<br>') for r in rows)
    out=['| '+' | '.join(cell(c) for c in rows[0])+' |','|'+'---|'*n]
    for r in rows[1:]: out.append('| '+' | '.join(cell(c) for c in r)+' |')
    return '\n'.join(out)
def el_md(e,imgw=6.0):
    t=e['t']
    if t=='para':
        s=esc(e['text'])
        if e.get('bold'): s='**'+s+'**'
        elif e.get('ital'): s='*'+s+'*'
        return s
    if t=='bul':
        s=esc(e['text'])
        if e.get('bold'): s='**'+s+'**'
        return '  '*e['lvl']+'- '+s
    if t=='cap':
        return '*'+esc(e['text'])+'*'
    if t=='table': return table_md(e['rows'])
    if t=='image':
        w=min(imgw,max(1.0,e['w']/451*6.0))
        return f"![]({e['file']}){{width={w:.2f}in}}"
    if t=='raw': return e['text']
    return ''
def join(els):
    out=[];prevbul=False
    for e in els:
        s=el_md(e)
        if not s: continue
        isbul=e['t']=='bul'
        if out:
            out.append('\n' if (isbul and prevbul) else '\n\n')
        out.append(s); prevbul=isbul
    return ''.join(out)
