import json
L=[l.split(' ',1) for l in open('list/names.txt').read().strip().split('\n')]
BAR=4*60/117.05;TS=24.8
seg=[(0,1.52,1.62,5.27),(5.49,7.28,7.42,10.60),(10.86,12.20,12.33,15.68),(15.88,17.55,17.72,21.0),(21.24,22.52,22.88,26.0)]
hs=[];V=[];t=.25
for a,b,c,d in seg:
    vr=t+.95;vn=vr+(b-a)+.12;e=vn+(d-c)+1.0
    hs.append([t,vr,vn,e]);V+=[(a,b,TS+vr),(c,d,TS+vn)];t=e-.25
F7=TS+t+.75;z=F7-TS;rows=[];gs=[];rest=L[5:];P=[rest[i:i+8] for i in range(0,len(rest),8)]
b=BAR/4
for g,p in enumerate(P):
    s=z+g*3*BAR;rows.append([[s+j*b/2-.38,s+j*b/2+.0] for j in range(len(p))]);gs.append([s-.55,s+3*BAR-.95])
TE=F7+len(P)*3*BAR-.3;D=round(TE+7.7,2)
print('F7',F7,'pages',len(P),[len(p) for p in P][-2:],'TE',TE,'D',D)
S=dict(hs=hs,rows=rows,gs=gs,TE=TE,D=D,F7=F7,V=V,BAR=BAR,TS=TS)
json.dump(S,open('aud/sched7.json','w'));open('film/sched7.js','w').write('const SH='+json.dumps(S)+';const L5='+json.dumps(L,ensure_ascii=False)+';')
