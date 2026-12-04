import json
S=1.12
d=lambda a,b:('d_s.wav',a/S,b/S); p=lambda a,b:('pat_s.wav',a/S,b/S)
DAY=[(d(0,2.38),d(2.38,8.58),p(0,10.3),d(8.58,11.56)),(d(11.91,13.83),d(13.83,19.62),p(10.3,18.95),d(19.62,22.66)),
     (d(23.01,24.51),d(24.51,30.83),p(18.95,28.06),d(30.83,33.87)),(d(34.21,36.13),d(36.13,42.99),p(28.06,35.2),d(42.99,46.34))]
NM=[6,5,7,8]
C=[];AU=[];L=lambda s:s[2]-s[1]
def put(s,at):AU.append([s[0],s[1],s[2],at])
# intro (scaled)
put(('io_s.wav',0,13.2/S),.5)
for c in [dict(kind='title',t0=0,dur=4.2),dict(kind='stat',t0=4.2,dur=2.2,n='٤',lab='أيام',bg=0),dict(kind='stat',t0=6.4,dur=2.2,n='٤',lab='مدارس مستضيفة',bg=1),dict(kind='stat',t0=8.6,dur=5.8,n='٧٤',lab='مدرسة',sub='تروي حكايةَ مبادراتِها',bg=2)]:
    c['t0']/=S;c['dur']/=S;C.append(c)
T=14.4/S
# criteria table
f1=('f_s.wav',0,7.35/S);f2=('f_s.wav',25.45/S,31.04/S)
put(f1,T+.3);g=T+.3+L(f1)+1.6;put(f2,g);tend=g+L(f2)+1.2
C.append(dict(kind='table',t0=T,dur=tend-T,v1=T+.3+L(f1)-1.0-T,v2=g-T,v3=g+2.3-T));T=tend+.3
for k,(A,B,Pt,Cm) in enumerate(DAY):
    a=dict(kind='dayA',k=k,t0=T,dur=max(2.2,L(A)+.6));put(A,T+.15);C.append(a);T+=a['dur']
    b=dict(kind='dayB',k=k,t0=T,dur=3.0);put(B,T+.2);C.append(b)
    s=dict(kind='sch',k=k,t0=T+3.0,dur=max(5.2,L(B)+.2-3.0+1.8));C.append(s);T=s['t0']+s['dur']
    pc=dict(kind='pat',k=k,t0=T,dur=L(Pt)+.9);put(Pt,T+.35);C.append(pc);T+=pc['dur']
    cm=dict(kind='com',k=k,t0=T,dur=max(L(Cm)+1.0,1.4+.28*NM[k]+1.0));put(Cm,T+.2);C.append(cm);T+=cm['dur']
    T+=2.1  # exit walk + train departs before next station
o1=('io_s.wav',13.25/S,17.2/S);o2=('io_s.wav',17.3/S,22.72/S)
C.append(dict(kind='out1',t0=T,dur=L(o1)+.6));put(o1,T+.2);T+=L(o1)+.6
C.append(dict(kind='out2',t0=T,dur=L(o2)+3.6));put(o2,T+.2);T+=L(o2)+3.6
END=round(T,2)
for c in C:c['t0']=round(c['t0'],3);c['dur']=round(c['dur'],3)
json.dump(dict(cards=C,END=END),open('wcards.json','w'),ensure_ascii=False)
open('wc.js','w').write('window.WC='+json.dumps(dict(cards=C,END=END),ensure_ascii=False)+';')
json.dump(AU,open('au.json','w'))
print(END);[print(c['kind'],c.get('k',''),c['t0'],c['dur']) for c in C]
