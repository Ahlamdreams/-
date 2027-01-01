import subprocess,numpy as np
s0=open('mix-far10.py').read();s6=open('mix-sum6.py').read()
sr=48000;B=8*60/118/2;D=34.5*B+2.55;N=int(D*sr);rng=np.random.default_rng(7);T=np.arange(N)/sr
i=s0.index('def rd(');j=s0.index('T1=9.6');exec(s0[i:j])
Q0,ST,C,X,RT,E,M2,E2,GG,PR=[k*B for k in(3,2,13,19.5,22.3,24,26.7,29.8,32.2,34.5)];SE=[1.58,1.66,2.18,1.96,1.97]
for k in range(5):
    t=Q0+k*ST;add(whoosh(1.0,1100),t-.4,.2);a=t+.45+SE[k];add(whoosh(.7,1700),a-.25,.12);boom(a,.1)
boom(Q0+ST+.45+.77,.2)                                  # the bead that falls
add(whoosh(2.6,800),C,.3);boom(C+3.45,.24)
add(whoosh(1.0,700),X,.2);boom(X+.9,.2);add(whoosh(1.1,1200),RT-.95,.3);boom(RT,.3);gl(RT+.02,.045)
S.tofile('ss.raw')
i=s6.index("for a,b in(('far'");j=s6.index('# one melody');exec(s6[i:j])
v=.84
for k in(0,13):seg(H8,0,2.66*B,k*B,.86,.03,.12);seg(I,fq(9.66),fq(10),(k+2.66)*B,g,.12,.03)
seg(I,fq(0),fq(6),3*B,g,.03,.03);seg(Q,fq(0),fq(4),9*B,.84,.03,.03)
seg(I,fq(0),fq(7),16*B,g,.03,.03);seg(I,fq(-8),fq(-1),23*B,g,.03,.03);seg(I,fq(0),fq(4.5),30*B,g,.03,.05)
seg(I,fq(34.5),len(I)/sr,34.5*B,g*1.05,.05,.05)
M*=np.interp(T,[0,.15,X,X+.6,RT-.5,RT,D-1.0,D],[0,1,1,.6,.6,1,1,0])[:,None].astype(np.float32);M.tofile('sm.raw')
W=np.zeros((N,2),np.float32);i=s6.index('def pv(');j=s6.index("a=rd('vo8a");exec(s6[i:j])
b=rd('vobar.mp3');o=rd('vo_thm.mp3');pv(b,0,4.0,GG+.1,lv(b));pv(o,26.02,27.2,PR+.1,lv(o))
W.tofile('vo.raw')
i=s0.index('R="-f f32le');exec(s0[i:].replace('volume=1.05','volume=1.16').replace('far10.wav','iqd3.wav'))
