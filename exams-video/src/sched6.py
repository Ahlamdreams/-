# film schedule for both songs; bars are measured on each nasheed's own grid
import json
H=[((0,1.22),(1.85,2.5),(2.78,4.8)),((5.4,6.7),(7.25,7.9),(8.15,10.2)),((10.64,11.82),(12.5,13.14),(13.4,15.2))]
d=lambda p:p[1]-p[0]
CF=dict(far=dict(bar=2.3077,ph=-.03,o0=3.8,T1=9.6,TS=22.0,g0=19,cut=(10,12),tail=11.6,sw=4.4,hit=9.25,vb=1.7),sal=dict(bar=2.4,ph=-.04,o0=2.4,T1=12.3,TS=21.3,g0=16,cut=None,tail=12.0,sw=8.05,hit=9.55,vb=8.15))
for k,C in CF.items():
    B=C['bar'];X=C['cut'];F0=C['o0']+C['g0']*B+C['ph']-((X[1]-X[0])*B if X else 0);TS=C['TS']
    def heroes(w):
        t=.35;V=[];hs=[]
        for R,T,N in H:
            h=t;a=h+.95;b=a+d(R)+.25;c=b+d(T)+.15;V+=[(R,a),(T,b),(N,c)];t=c+d(N)+1.55*w;hs.append([h,a,c,t])
        return t,V,hs
    z=F0-TS-.384;lo,hi=0,4
    for _ in range(50):
        m=(lo+hi)/2
        if heroes(m)[0]<z-.4:lo=m
        else:hi=m
    _,V,hs=heroes(lo);rows=[];gs=[];b=0
    for n,nb in((4,6),(4,6),(3,4)):
        rows.append([[z+(b+j)*B,z+(b+j)*B+.5] for j in range(n)]);b+=nb;gs.append([z+(b-nb)*B-.25,z+b*B-(.55 if b==16 else 1.0)])
    TE=F0+16*B-.40;D=round(TE+C['tail'],1);S=dict(T1=C['T1'],TS=TS,TE=TE,D=D,F0=F0,hs=hs,rows=rows,gs=gs,sw=C['sw'],hit=C['hit'],vb=TE+C['vb'],o0=C['o0'],bar=B,ph=C['ph'],cut=X,V=[[*p,TS+a] for p,a in V])
    print(k,'hold',round(1.55*lo,2),'F0',round(F0,2),'TE',round(TE,2),'D',D,[round(TS+h[2],1) for h in hs]);json.dump(S,open(f'aud/sch_{k}.json','w'));open(f'film/sch_{k}.js','w').write('const SH='+json.dumps(S)+';')
