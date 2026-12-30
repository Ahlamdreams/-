# audio for the "far" and "sal" films: python3 mix-nw.py far|sal
import subprocess,json,sys,numpy as np
k=sys.argv[1];SC=json.load(open(f"sch_{k}.json"));FAR=k=="far"
sr=48000;D=SC["D"];TE=SC["TE"];TS=SC["TS"];T1=SC["T1"];N=int(D*sr);rng=np.random.default_rng(7);T=np.arange(N)/sr
def rd(f):return np.frombuffer(subprocess.run(f"ffmpeg -v error -i {f} -f f32le -ac 2 -ar 48000 -".split(),capture_output=True).stdout,np.float32).reshape(-1,2).copy()
def put(B,x,at,g=1):
    i=int(at*sr);x=x[:max(0,N-i)];B[i:i+len(x)]+=x*g
S=np.zeros((N,2),np.float32)
def add(s,at,v,pan=0):
    i=int(at*sr);s=s[:max(0,N-i)];S[i:i+len(s),0]+=s*v*(1-max(0,pan));S[i:i+len(s),1]+=s*v*(1+min(0,pan))
def whoosh(d,fc=1500):
    n=int(d*sr);F=np.fft.rfft(rng.standard_normal(n));f=np.fft.rfftfreq(n,1/sr);z=np.fft.irfft(F*np.exp(-((np.log(f+1)-np.log(fc))/.8)**2),n);u=np.linspace(0,1,n);z*=np.where(u<.6,(u/.6)**2.5,((1-u)/.4)**1.6);return z/np.abs(z).max()
def chime(f,d=1.1):
    u=np.arange(int(d*sr))/sr;return sum(a*np.sin(2*np.pi*f*h*u)*np.exp(-u*q) for h,a,q in((1,1,4.5),(2.01,.4,8),(3.9,.18,13)))*np.minimum(1,u*400)
P=[1047,1175,1319,1568,1760,2093,2349,2637]
def gl(at,v,fs=P):
    for i,f in enumerate(fs):add(chime(f),at+i*.05,v,i/len(fs)-.5)

def boom(at,v,f=52):
    u=np.arange(int(1.6*sr))/sr;add(np.sin(2*np.pi*(f*u+18*(1-np.exp(-u*14))/14))*np.exp(-u*3.2),at,v)
for i,a in enumerate((.3,.7,1.1,1.5)):gl(a,.028,P[i:i+3])
if FAR:
    n=int(1.5*sr);u=np.arange(n)/sr;g=rng.standard_normal(n);F=np.fft.rfft(g);f=np.fft.rfftfreq(n,1/sr);gr=np.fft.irfft(F*np.exp(-((f-5200)/1900)**2),n);gr/=np.abs(gr).max();add(gr*(.55+.45*np.sign(np.sin(2*np.pi*13*u)))*np.sin(np.pi*u/1.5)**.7,5.35,.05)  # stone being cut
    for a in np.arange(5.45,6.8,.17):add(chime(2200+900*rng.random(),.4),a,.035,rng.random()-.5)
    gl(6.85,.06);boom(6.85,.22);gl(7.25,.05);add(chime(1568),7.3,.09);add(whoosh(1.5,1000),8.6,.30);boom(T1,.30);gl(T1+.1,.06);add(whoosh(1.0),11.5,.13)
else:
    add(whoosh(2.6,700),.2,.10);add(whoosh(1.6,600),4.4,.13);add(whoosh(1.8,1300),5.8,.14)
    for i,a in enumerate(np.arange(5.8,8.1,.19)):add(chime([784,880,1047,1175,1319,1568][i%6],.9),a,.03,(-1)**i*.5)
    gate=rd("sfx_gate.mp3")[:int(4.2*sr)];gate[-sr//2:]*=np.linspace(1,0,sr//2)[:,None];put(S,gate,8.75,1.5);boom(9.0,.2);add(whoosh(1.4,1100),11.2,.26);gl(T1+.05,.05)
ti=T1+(3.8 if FAR else 1.7);gl(ti,.045);add(whoosh(1.0),TS-.1,.15)
for h,vr,vn,e in SC["hs"]:
    add(whoosh(.9),TS+h+.1,.13);boom(TS+h+.68,.10);gl(TS+vn,.045)
for i,r in enumerate([q[0] for g in SC["rows"] for q in g]):
    add(whoosh(.55,900),TS+r-.1,.06,.3);add(chime([784,880,1047,1175][i%4] if FAR else [587,659,784,880][i%4]),TS+r+.384,.04,.3)
for g in SC["gs"]:add(whoosh(1.0,800),TS+g[1],.13)
add(whoosh(1.1),TE-.35,.18);gl(TE+1.0,.045);gl(TE+SC["sw"],.04);boom(TE+SC["hit"],.28);gl(TE+SC["hit"],.06)
S.tofile(f"ss_{k}.raw")
V=rd(f"nas_{k}.mp3");I=rd(f"nas_{k}_i.wav");B=SC["bar"];ph=SC["ph"];b=lambda n:n*B+ph
if FAR:
    p=.27*B  # the choir's pick-up before the bar
    segs=[(V,0,18.35),(I,18.35,b(10.5)),(I,b(12.5),b(19)),(V,b(19),b(29)-p),(V,b(20)-p,b(26)),(I,b(28),b(30)-p),(V,b(20)-p,b(22)),(I,b(35),83.9)]
else:
    segs=[(V,0,19.1),(I,19.1,b(16)),(V,b(16),b(28)),(V,b(16),b(23)+.95),(I,b(32)+.95,83.0)]
M=np.zeros((N,2),np.float32);at=SC["o0"];X=.03;G=[]
for src,a,z in segs:
    x=src[int(max(0,a-X)*sr):int((z+X)*sr)].copy();n=int(2*X*sr);r=np.sqrt(np.linspace(0,1,n))[:,None]
    if a>0:x[:n]*=r
    if len(x)>n:x[-n:]*=r[::-1]
    print("seg","V" if src is V else "I",round(a,2),"film",round(at,2),"->",round(at+z-a,2));put(M,x,at-(X if a>0 else 0));at+=z-a
F0=SC["F0"];o=SC["o0"]
g=[.75,.85,1.0,1.0,.62,.62,1.0,1.0,1.0,0] if FAR else [1.5,1.4,1.15,1.05,1.05,1.05,1.05,1.05,1.05,0]
M*=np.interp(T,[o,T1,T1+2.6,TS-.2,TS+.8,F0-.6,F0,TE,D-1.6,D],g)[:,None];M.astype(np.float32).tofile(f"sm_{k}.raw")
B2=np.zeros((N,2),np.float32)
def pv(x,a,z,s,g=1):
    y=x[int(a*sr):int(z*sr)].copy()*g;f=int(.02*sr);y[:f]*=np.linspace(0,1,f)[:,None];y[-f:]*=np.linspace(1,0,f)[:,None];put(B2,y,s)
lv=lambda x:.11/np.sqrt((x[np.abs(x).max(1)>.02]**2).mean())
a=rd(f"vo_{k}.mp3");n=rd("vo_names.mp3");e=rd("vo_thm.mp3")
for q in ([(0,4.6,.4),(4.86,8.3,5.2),(8.46,12.0,8.95)] if FAR else [(0,3.72,.4),(3.84,7.55,4.35),(7.68,11.52,8.4)]):pv(a,*q,lv(a))
for p0,p1,s in SC["V"]:pv(n,p0,p1,s,lv(n))
pv(e,26.02,27.2,SC["vb"],lv(e));B2.tofile(f"vo_{k}.raw")
R="-f f32le -ar 48000 -ac 2 -i".split()
out=f"{k}.wav"
fc=f"[1]highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.10,apad,atrim=0:{D},asplit[v1][v2];[2][v1]sidechaincompress=threshold=0.04:ratio=3.2:attack=60:release=450[md];[md][0][v2]amix=inputs=3:normalize=0,volume=1.05,alimiter=limit=0.83:level=0[x]"
subprocess.run(["ffmpeg","-nostdin","-v","error","-y",*R,f"ss_{k}.raw",*R,f"vo_{k}.raw",*R,f"sm_{k}.raw","-filter_complex",fc,"-map","[x]","-t",str(D),out],check=True)
print([l.strip() for l in subprocess.run(["ffmpeg","-nostdin","-nostats","-hide_banner","-i",out,"-af","ebur128=peak=true:framelog=quiet","-f","null","-"],capture_output=True,text=True).stderr.splitlines() if "I: " in l or "Peak:" in l])

x=np.frombuffer(subprocess.run(f"ffmpeg -v error -i {k}.wav -f f32le -ac 1 -ar 8000 -".split(),capture_output=True).stdout,np.float32)
L=lambda y,s:[int(20*np.log10(np.sqrt((y[int(i*s):int((i+3)*s)]**2).mean())+1e-6)) for i in range(0,int(D),3)]
print("mix",L(x,8000));print("mus",L(M.mean(1),sr));print("voc",L(B2.mean(1),sr))
