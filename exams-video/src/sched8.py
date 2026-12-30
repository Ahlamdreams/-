import json
L=[l.split(' ',1) for l in open('list/names4.txt').read().strip().split('\n')]
BAR=4*60/117.05;TS=27.3
seg=[(.12,1.42,1.45,4.84),(4.98,6.86,6.88,9.80),(9.94,11.27,11.29,14.52),(14.56,16.49,16.50,19.64),(19.76,21.2,21.21,24.0)]
hs=[];V=[];duo=[];t=.2
for k,(a,b,c,d) in enumerate(seg):
    vr=t+.85;vn=vr+(b-a)+.05;e=vn+(d-c)+(.45 if k<4 else 1.1)
    hs.append([t,vr,vn,e]);V+=[(a,b,TS+vr),(c,d,TS+vn)];t=e-.25
    if k in(1,3):duo.append([k-1,k,e,e+3.3]);t=e+3.3-.25
F7=TS+t+.75;z=F7-TS;rows=[];gs=[];rest=L[5:];P=[rest[i:i+8] for i in range(0,len(rest),8)];b=BAR/4
for g,p in enumerate(P):
    s=z+g*3*BAR;rows.append([[s+j*b/2-.38,s+j*b/2] for j in range(len(p))]);gs.append([s-.55,s+3*BAR-.95])
TE=F7+len(P)*3*BAR-.3;D=round(TE+7.7,2);print('F7',F7,'TE',TE,'D',D,'duo',duo)
S=dict(hs=hs,duo=duo,rows=rows,gs=gs,TE=TE,D=D,F7=F7,V=V,BAR=BAR,TS=TS)
json.dump(S,open('aud/sched8.json','w'));open('film/sched8.js','w').write('const SH='+json.dumps(S)+';const L5='+json.dumps(L,ensure_ascii=False)+';')
