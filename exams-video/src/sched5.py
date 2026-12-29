# ranks 1-3 are announced by voice; from rank 4 the nasheed sings and each pearl lands on a downbeat
import json
BAR=2.3077;TS=21.2;F7=41.42
H=[((0,1.22),(1.85,2.5),(2.78,4.8)),((5.4,6.7),(7.25,7.9),(8.15,10.2)),((10.64,11.82),(12.5,13.14),(13.4,15.2))]
GROUPS=[4,4,3];d=lambda p:p[1]-p[0]
def heroes(w):
    t=.35;V=[];hs=[]
    for R,T,N in H:
        h=t;a=h+1.05;b=a+d(R)+.3;c=b+d(T)+.18;V+=[(R,a),(T,b),(N,c)];t=c+d(N)+1.55*w;hs.append([h,a,c,t])
    return t,V,hs
z=F7-TS-.384;lo,hi=0,4
for _ in range(50):
    m=(lo+hi)/2
    if heroes(m)[0]<z-.4:lo=m
    else:hi=m
_,V,hs=heroes(lo);rows=[];gs=[];k=0
for i,n in enumerate(GROUPS):
    last=i==len(GROUPS)-1;rows.append([[z+(k+j)*BAR,z+(k+j)*BAR+.5] for j in range(n)]);nb=n+2
    gs.append([z+k*BAR-.25,z+(k+nb)*BAR-(.75 if last else 1.0)]);k+=nb
TE=F7+k*BAR-.45;D=round(TE+8,1);print('hold',round(1.55*lo,2),'bars',k,'TE',round(TE,2),'D',D)
json.dump(dict(V=[[*p,TS+a] for p,a in V],rowt=[TS+r[0] for g in rows for r in g],names=[TS+r[1] for g in rows for r in g]+[TS+h[2] for h in hs],hs=hs,TE=TE,D=D,F7=F7,falls=[TS+g[1] for g in gs]),open('aud/sched5.json','w'))
open('film/sched5.js','w').write('const SH='+json.dumps(dict(hs=hs,rows=rows,gs=gs,TE=TE,D=D))+';')
