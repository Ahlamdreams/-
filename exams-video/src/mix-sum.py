import subprocess,numpy as np
s0=open('mix-far10.py').read()
sr=48000;B=8*60/118/2;D=84.7;N=int(D*sr);rng=np.random.default_rng(7);T=np.arange(N)/sr
i=s0.index('def rd(');j=s0.index('T1=9.6');exec(s0[i:j])
A1,A2,A3,F0,F1,F2,F3,C0,C1,E0,E1=3*B,8*B,12*B,16*B,19*B,23*B,25.5*B,28*B,32*B,35*B,38*B
gl(.5,.03,P[:3]);add(whoosh(1.2),A1-.5,.2)
def fill(at,d,n):
    for k in range(n):add(chime(P[(k*3)%8]*(1 if k<n/2 else 1.5),.8),at+k*d/n,.014+.0006*k,(-1)**k*.5)
fill(A1+.4,2.6,20);gl(A1+3.45,.05)
for a in(A2,A3,F1,F2,F3,E0):add(whoosh(1.1),a-.45,.17);gl(a+.15,.035)
add(whoosh(1.5,900),F0-.8,.28);boom(F0+.1,.18);boom(F0+5.6,.16);gl(F0+5.6,.05)
fill(F1+.4,2.6,20);add(whoosh(1.5,900),C0-.8,.3);boom(C0+.1,.2);fill(C0+.7,3.3,26);gl(C0+4.1,.06);add(whoosh(1.4,1300),C1-.2,.25);fill(C1,1.3,18);boom(C1+1.3,.16);gl(C1+1.3,.06);gl(E1+.1,.05)
S.tofile('ss.raw')
subprocess.run('ffmpeg -nostdin -v error -y -i far2.mp3 -af aresample=48000,rubberband=tempo=1.0535714:pitchq=quality far2s.wav'.split(),check=True)
V=rd('nas7.mp3');Q=rd('far2s.wav');M=np.zeros((N,2),np.float32);r=112/118
def seg(Y,a,b,at,g=1,fi=.05,fo=.05):
    s=max(0,a-fi/2);e=min(len(Y)/sr,b+fo/2);x=Y[int(s*sr):int(e*sr)].copy()*g;n=int(fi*sr);x[:n]*=np.sqrt(np.linspace(0,1,n))[:,None];n=int(fo*sr);x[-n:]*=np.sqrt(np.linspace(1,0,n))[:,None]
    t=at-(a-s)
    if t<0:x=x[int(-t*sr):];t=0
    put(M,x,t)
db=17.36;q=lambda k:db+k*B;f0=17.59*r;fq=lambda k:f0+k*B
gq=1.15 # the second song sits about a decibel lower
seg(V,q(28),q(32),0,.9,.6);seg(V,q(8),q(10),4*B,.9);seg(V,q(9),q(11)-.3,6*B,.9);seg(V,q(20)-.3,q(28),A2-.3,.9,.05,.7)
seg(Q,fq(-7)-.2,fq(0),F0-.2,.9*gq,.7);seg(Q,fq(0+8)-0,fq(13),F2,.9*gq,.05,.6)
seg(V,q(28)-.1,q(32)-.3,C0-.1,.9,.4);seg(V,q(8)-.3,q(11)-.3,C1-.3,.9);seg(V,q(48)-.3,len(V)/sr,E0-.3,.9)
M*=np.interp(T,[0,.5,D-1.2,D],[0,1,1,0])[:,None].astype(np.float32);M.tofile('sm.raw')
X0,X1,X2,X3=map(float,__import__('sys').argv[1:5]);W=np.zeros((N,2),np.float32)
def pv(x,a,b,s,g=1):
    y=x[int(a*sr):int(b*sr)].copy()*g;f=int(.02*sr);y[:f]*=np.linspace(0,1,f)[:,None];y[-f:]*=np.linspace(1,0,f)[:,None];put(W,y,s)
lv=lambda x:.11/np.sqrt((x[np.abs(x).max(1)>.02]**2).mean())
a=rd('vo8a.mp3');h=rd('vo9n.mp3');g=rd('vo_far.mp3');o=rd('vo_thm.mp3');m=rd('vo283.mp3')
pv(a,0,5.0,.5,lv(a));pv(a,12.75,15.5,A1+3.5,lv(a));e=rd('voasl.mp3');pv(e,X0,X1,A1+6.35,lv(e))
pv(g,0,4.6,F0+.4,lv(g));pv(h,5.3,8.2,F1+3.5,lv(h));pv(e,X2,X3,F1+6.35,lv(e))
pv(m,0.05,4.96,C0+4.35,lv(m)*1.05);pv(a,15.66,18.85,C0+9.45,lv(a)) ;pv(a,18.88,21.6,C1+4.4 if 0 else C0+12.45,lv(a)*.98)
pv(o,26.02,27.2,82.62,lv(o));W.tofile('vo.raw')
i=s0.index('R="-f f32le');exec(s0[i:].replace('volume=1.05','volume=.88').replace('far10.wav','sum.wav').replace('threshold=0.04:ratio=3.2','threshold=0.035:ratio=4.5'))
x=rd('sum.wav').mean(1);k=len(x)//sr;print((20*np.log10(np.sqrt((x[:k*sr].reshape(k,-1)**2).mean(1))+1e-6)).round().astype(int).tolist())
