import json
S=1.12
d=lambda a,b:('d_s.wav',a/S,b/S); p=lambda a,b:('pat_s.wav',a/S,b/S)
DAY=[(d(0,2.38),d(2.38,8.58),p(0,10.3),d(8.58,11.56)),(d(11.91,13.83),d(13.83,19.62),p(10.3,18.95),d(19.62,22.66)),
     (d(23.01,24.51),d(24.51,30.83),p(18.95,28.06),d(30.83,33.87)),(d(34.21,36.13),d(36.13,42.99),p(28.06,35.2),d(42.99,46.34))]
NM=[6,5,7,8];C=[];AU=[];L=lambda s:s[2]-s[1]
def put(s,at):AU.append([s[0],s[1],s[2],at])
put(('io_s.wav',0,9.3),.4)
C+= [dict(kind='title',t0=0,dur=9.7,p1=3.3,p2=4.7,p3=6.8),dict(kind='region',t0=9.9,dur=3.0)]
T=12.9
for k,(A,B,Pt,Cm) in enumerate(DAY):
    a=dict(kind='dayA',k=k,t0=T,dur=max(3.2,L(A)+.8));put(A,T+.3);C.append(a);T+=a['dur']
    b=dict(kind='dayB',k=k,t0=T,dur=3.0);put(B,T+.2);C.append(b)
    s=dict(kind='sch',k=k,t0=T+3.0,dur=max(5.2,L(B)+.2-3.0+1.8));C.append(s);T=s['t0']+s['dur']
    pc=dict(kind='pat',k=k,t0=T,dur=L(Pt)+.9);put(Pt,T+.35);C.append(pc);T+=pc['dur']
    cm=dict(kind='com',k=k,t0=T,dur=max(L(Cm)+1.0,1.4+.28*NM[k]+1.0));put(Cm,T+.2);C.append(cm);T+=cm['dur']
o1=('io_s.wav',11.83,15.36);o2=('io_s.wav',15.45,20.29)
T+=.6
C.append(dict(kind='out1',t0=T,dur=L(o1)+1.0));put(o1,T+.5);T+=L(o1)+1.0
C.append(dict(kind='out2',t0=T,dur=L(o2)+4.0));put(o2,T+.2);T+=L(o2)+4.0
END=round(T,2)
for c in C:
    for kk in ('t0','dur'):c[kk]=round(c[kk],3)
open('wc.js','w').write('window.WC='+json.dumps(dict(cards=C,END=END),ensure_ascii=False)+';')
json.dump(dict(cards=C,END=END),open('wcards.json','w'),ensure_ascii=False)
json.dump(AU,open('au.json','w'))
print(END)
