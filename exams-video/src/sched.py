import json
H=[((0,1.22),(1.85,2.5),(2.78,4.8)),((5.4,6.7),(7.25,7.9),(8.15,10.2)),((10.64,11.82),(12.5,13.14),(13.4,15.2))]
L=[((15.63,16.9),(17.25,19.28)),((19.76,21.15),(21.47,23.67)),((24.02,25.42),(25.72,27.9)),((28.28,29.6),(29.9,31.9)),((32.26,33.58),(33.9,35.94)),((36.3,37.6),(37.95,40.04)),((40.36,41.67),(41.97,44.0)),((44.47,46.15),(46.44,48.6)),((48.94,50.6),(50.9,52.88)),((53.2,54.9),(55.23,57.27)),((57.69,59.35),(59.64,61.8))]
TS,TE=21.2,89.2;d=lambda p:p[1]-p[0]
def build(w):
    t=.35;V=[];hs=[];rows=[];gs=[]
    for R,T,N in H:
        h=t;a=h+1.05;b=a+d(R)+.3;c=b+d(T)+.18;V+=[(R,a),(T,b),(N,c)];t=c+d(N)+1.55*w;hs.append([h,a,c,t])
    t+=.45
    for g in range(0,len(L),4):
        s=t;grp=[]
        for R,N in L[g:g+4]:
            a=t+.15;b=a+d(R)+.1;V+=[(R,a),(N,b)];grp.append([t,b]);t=b+d(N)+.2*w
        t+=1.35*w;gs.append([s,t]);rows.append(grp);t+=.45
    return t-.45+.3,V,hs,rows,gs
lo,hi=0,4
for _ in range(50):
    m=(lo+hi)/2
    if build(m)[0]<TE-TS:lo=m
    else:hi=m
tot,V,hs,rows,gs=build(lo);print('w',round(lo,2),round(tot,2),gs)
json.dump(dict(V=[[*p,round(TS+a,3)] for p,a in V],rowt=[TS+r[0] for g in rows for r in g],names=[TS+r[1] for g in rows for r in g]+[TS+h[2] for h in hs],hs=hs),open('aud/sched.json','w'))
open('film/sched.js','w').write('const SH='+json.dumps(dict(hs=hs,rows=rows,gs=gs))+';')
