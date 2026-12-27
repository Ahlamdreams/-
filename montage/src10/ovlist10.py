import json, build10 as build3
from spec10 import CHAPS, VO
build3.timing()
def anim(o):
    k=o['k']
    if k=='sub': return 0.8
    if k=='tag': return 0.9
    if k=='quote': return 1.0
    if k=='chap': return 1.7
    if k=='title': return 2.3
    if k=='stat': return 2.3
    if k=='grid': return 0.3+len(o['items'])*0.18+1.6
    if k=='bub': return 0.15+(len(o['items'])-1)*o['st']+0.7
    if k=='ba': return 1.3
    if k=='kara': return 99
    if k=='chart': return 3.0
    if k=='team': return 1.7
    if k=='impact': return o['t2']+2.3
    if k=='gp': return 3.0
    if k=='noor': return 1.6
    if k=='fx': return 0.55+len(o['items'])*o.get('st',0.75)+1.2
    if k=='flow': return 0.3+len(o['items'])*o.get('st',0.8)+0.6
    if k=='card': return 0.5+3*o.get('st',0.42)+1.9
    if k=='steps': return 0.4+len(o['items'])*o.get('st',0.8)+0.5
import hashlib
def hid(o,du): return hashlib.md5((json.dumps(o,ensure_ascii=False,sort_keys=True)+str(du)).encode()).hexdigest()[:10]
L=[]
chs=dict(CHAPS)
for cn,sh in CHAPS:
    for s in sh:
        for j,(o,dl,du) in enumerate(s.get('ov',[])):
            L.append(dict(id=hid(o,du),o=o,T=s['T']+dl,dur=du,anim=min(anim(o),du-0.5)))
for name,(o,cn,idx,dl,du) in VO.items():
    s=chs[cn][idx]; L.append(dict(id=name+'_'+hid(o,du),o=o,T=s['T']+dl,dur=du,anim=anim(o)))
L.sort(key=lambda x:x['T'])
json.dump(L,open('ovlist10.json','w'),ensure_ascii=False,indent=0)
json.dump(L[0::2],open('ov10A.json','w'),ensure_ascii=False); json.dump(L[1::2],open('ov10B.json','w'),ensure_ascii=False)
for x in L: print(x['id'],round(x['T'],2),x['dur'],round(x['anim'],2))
print(len(L))
