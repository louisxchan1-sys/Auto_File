"""簡易 PowerShell 語法檢查：引號、括號平衡（單/雙引號、反引號、"$()" 子運算式、註解、here-string）。"""
import sys
class P:
    def __init__(s,t): s.t=t; s.i=0; s.errs=[]
    def line(s,i=None): return s.t.count('\n',0,s.i if i is None else i)+1
    def code(s, close=None):
        t=s.t; pairs={'(':')','{':'}','[':']'}
        while s.i<len(t):
            c=t[s.i]
            if t.startswith('<#',s.i):
                j=t.find('#>',s.i)
                if j<0: s.errs.append(f'{s.line()}: <# 未關閉'); s.i=len(t); return
                s.i=j+2; continue
            if c=='#': j=t.find('\n',s.i); s.i=len(t) if j<0 else j; continue
            if t.startswith("@'",s.i) or t.startswith('@"',s.i):
                end='\n'+t[s.i+1]+'@'; j=t.find(end,s.i)
                if j<0: s.errs.append(f'{s.line()}: here-string 未關閉'); s.i=len(t); return
                s.i=j+len(end); continue
            if c=='`': s.i+=2; continue
            if c=="'":
                st=s.i; j=s.i+1
                while True:
                    k=t.find("'",j)
                    if k<0: s.errs.append(f'{s.line(st)}: 單引號未關閉'); s.i=len(t); return
                    if k+1<len(t) and t[k+1]=="'": j=k+2; continue
                    break
                if '\n' in t[st:k]: s.errs.append(f'{s.line(st)}: 單引號字串跨行（多半漏了引號）')
                s.i=k+1; continue
            if c=='"': st=s.i; s.i+=1; s.dq(st); continue
            if c in pairs:
                st=s.i; s.i+=1; s.code(pairs[c])
                if s.i>=len(t) and not getattr(s,'_closed',False): s.errs.append(f'{s.line(st)}: {c} 未關閉'); return
                s._closed=False; continue
            if c in ')}]':
                if c==close: s.i+=1; s._closed=True; return
                s.errs.append(f'{s.line()}: 多出或不配對的 {c}'); s.i+=1; continue
            s.i+=1
    def dq(s,st):
        t=s.t
        while s.i<len(t):
            c=t[s.i]
            if c=='`': s.i+=2; continue
            if c=='"':
                if s.i+1<len(t) and t[s.i+1]=='"': s.i+=2; continue
                if '\n' in t[st:s.i]: s.errs.append(f'{s.line(st)}: 雙引號字串跨行（請核對）')
                s.i+=1; return
            if t.startswith('$(',s.i):
                s.i+=2; s.code(')'); s._closed=False; continue
            s.i+=1
        s.errs.append(f'{s.line(st)}: 雙引號未關閉')
bad=0
for p in sys.argv[1:]:
    x=P(open(p,encoding='utf-8-sig').read()); x.code(); bad+=len(x.errs)
    print(p,'OK' if not x.errs else ''); [print('  ',e) for e in x.errs[:5]]
sys.exit(1 if bad else 0)
