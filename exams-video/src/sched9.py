import json
L=[]
for l in open('list6/names.txt').read().strip().split('\n'):
    r,n=l.split(' ',1);w=n.split(' ');i=w.index('بن')   # الطالبة بنت الأب بن الجد + great-grandfather + القبيلة
    L.append([r,' '.join(w[:i+2]+(w[i+3:]))])
assert len(L)==144
open('list6/names4.txt','w').write('\n'.join(' '.join(x) for x in L))
BT=60/112;TS=27.3;PG=10*BT
RW=dict(a=(.12,1.42),a2=(4.98,6.86),b=(9.94,11.27),b2=(14.56,16.49),c=(19.76,21.2))
rk=['a','a2','b','b2','b2','b2','c'];nm=[(8.44,11.36),(11.64,14.28),(14.58,17.38),(17.62,20.17),(20.43,23.30),(23.55,26.37),(26.61,29.68)]
G={1:(0,1,3.3),5:(2,5,4.6)};hs=[];V=[];duo=[];t=.2
for k in range(7):
    a,b=RW[rk[k]];c,d=nm[k];vr=t+.8;vn=vr+(b-a)+.05;e=vn+(d-c)+(.35 if k<6 else .9)
    hs.append([t,vr,vn,e]);V+=[(a,b,TS+vr,'r'),(c,d,TS+vn,'n')];t=e-.25
    if k in G:p,q,h=G[k];duo.append([p,q,e,e+h]);t=e+h-.25
F7=TS+t+.7;z=F7-TS;rest=L[7:];P=[rest[i*8:i*8+8] for i in range(16)]+[rest[128:]];assert sum(map(len,P))==137
rows=[];gs=[]
for g,p in enumerate(P):
    s=z+g*PG;rows.append([[s+j*BT/2-.38,s+j*BT/2] for j in range(len(p))]);gs.append([s-.55,s+PG-.95])
TE=F7+len(P)*PG-.3;D=round(TE+7.0,2);print('F7',F7,'TE',TE,'D',D,'pages',len(P),'duo',duo)
S=dict(hs=hs,duo=duo,rows=rows,gs=gs,TE=TE,D=D,F7=F7,V=V,BT=BT,PG=PG,TS=TS)
json.dump(S,open('aud/sched9.json','w'));open('film/sched9.js','w').write('const SH='+json.dumps(S)+';const L5='+json.dumps(L,ensure_ascii=False)+';')
