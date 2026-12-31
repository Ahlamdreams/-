import subprocess,numpy as np
s0=open('mix-far10.py').read()
sr=48000;B=8*60/118/2;D=94.36;N=int(D*sr);rng=np.random.default_rng(7);T=np.arange(N)/sr
i=s0.index('def rd(');j=s0.index('T1=9.6');exec(s0[i:j])
A2,A3,F0,L6,F3,C0,C1,H0,E0=15.25,10*B,14*B,22*B,25.2*B,27.5*B,33*B,34.55*B,40*B;F2=F0+12.65;EE=E0+10.2
gl(.1,.04)
def fill(at,d,n):
    for k in range(n):add(chime(P[(k*3)%8]*(1 if k<n/2 else 1.5),.8),at+k*d/n,.012+.0005*k,(-1)**k*.5)
fill(1.0,2.6,18);gl(3.8,.045);fill(F0+2.2,1.7,14);gl(F0+3.9,.045)
for a in(A2,F2):add(whoosh(1.1),a-.45,.17);gl(a+.15,.04)
add(whoosh(2.2,900),F0-.6,.32);boom(F0+1.85,.16);gl(F0+1.85,.05);add(whoosh(1.4,1000),F3-.1,.22)
add(whoosh(2.4,900),C0-.1,.34);fill(C0+.4,2.2,22);boom(C0+2.6,.24);gl(C0+2.6,.06);add(whoosh(1.0),C1-.45,.2);boom(C1+.1,.16);gl(C1+.1,.055)
add(whoosh(2.0,900),H0,.24);boom(H0+2.3,.18);gl(H0+2.3,.05);add(whoosh(1.1),E0-.45,.18);gl(EE+.1,.045)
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
seg(V,q(-8),q(-5),0,.95,.2,.3);seg(V,q(28),q(32),3*B,.9,.3);seg(V,q(8),q(11)-.3,7*B,.9);seg(V,q(20)-.3,q(24)-.42,A3-.3,.95,.05,.4)
seg(Q,fq(-8),fq(0)-.05,F0,.9*gq,.35);seg(Q,fq(8),fq(13),L6,.95*gq,.05,.5)
seg(V,q(28)-.1,q(32),27*B-.1,.9,.4);seg(V,q(8),q(11),31*B,.9,.05,.3)
seg(Q,fq(18),fq(24),34*B,.95*gq,.3,.5);seg(V,q(8),q(11)-.35,E0,.9,.3);seg(V,q(52)-.35,len(V)/sr,E0+3*B-.35,.95)
M*=np.interp(T,[0,.15,D-1.0,D],[0,1,1,0])[:,None].astype(np.float32);M.tofile('sm.raw')
X0,X1,X2,X3=map(float,__import__('sys').argv[1:5]);W=np.zeros((N,2),np.float32)
def pv(x,a,b,s,g=1):
    y=x[int(a*sr):int(b*sr)].copy()*g;f=int(.02*sr);y[:f]*=np.linspace(0,1,f)[:,None];y[-f:]*=np.linspace(1,0,f)[:,None];put(W,y,s)
lv=lambda x:.11/np.sqrt((x[np.abs(x).max(1)>.02]**2).mean())
a=rd('vo8a.mp3');h=rd('vo9n.mp3');g=rd('vo_far.mp3');o=rd('vo_thm.mp3');m=rd('vo283.mp3')
e=rd('voasl.mp3');b=rd('vobar.mp3')
pv(a,12.75,18.87,4.95,lv(a));pv(e,X0,X1,11.2,lv(e));pv(a,18.88,21.6,16.05,lv(a)*.98)
pv(h,5.3,8.2,F0+3.05,lv(h));pv(a,15.68,18.87,F0+6.1,lv(a));pv(e,X2,X3,F0+9.4,lv(e));pv(a,18.88,21.6,F0+13.25,lv(a)*.98)
pv(m,0.05,4.96,C0+2.9,lv(m)*1.05);pv(a,15.68,18.87,C0+7.85,lv(a));pv(a,18.88,21.6,C1+.5,lv(a)*.98)
pv(b,0,4.0,E0+1.05,lv(b));pv(o,26.02,27.2,EE+.1,lv(o));W.tofile('vo.raw')
i=s0.index('R="-f f32le');exec(s0[i:].replace('volume=1.05','volume=.88').replace('far10.wav','sum4.wav').replace('threshold=0.04:ratio=3.2','threshold=0.035:ratio=4.5'))
x=rd('sum4.wav').mean(1);k=len(x)//sr;print((20*np.log10(np.sqrt((x[:k*sr].reshape(k,-1)**2).mean(1))+1e-6)).round().astype(int).tolist())
