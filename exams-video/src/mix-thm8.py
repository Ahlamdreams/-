# A: opening narration + original nasheed.  B: full narration + effects, no music (a licensed track is added in-app).
import subprocess,json,numpy as np
SC=json.load(open('sched8.json'))
sr=48000;D=SC['D'];TE=SC['TE'];N=int(D*sr);rng=np.random.default_rng(7);T=np.arange(N)/sr
def rd(f):return np.frombuffer(subprocess.run(f"ffmpeg -v error -i {f} -f f32le -ac 2 -ar 48000 -".split(),capture_output=True).stdout,np.float32).reshape(-1,2).copy()
def put(B,x,at,g=1):
    i=int(at*sr);x=x[:max(0,N-i)];B[i:i+len(x)]+=x*g
S=np.zeros((N,2),np.float32)
sea=rd("sfx_sea.mp3");n=int(1.4*sr);u=np.linspace(0,1,n)
low=np.fft.irfft(np.fft.rfft(rng.standard_normal(6*sr))*np.exp(-(np.fft.rfftfreq(6*sr,1/sr)/170)**2),6*sr);low/=np.abs(low).max()
bed=np.stack([low,np.roll(low,900)],1)*np.interp(np.arange(6*sr)/sr,[0,.8,4.4,5.4,6],[0,.22,.3,.1,0])[:,None];put(S,bed.astype(np.float32),0)
pk=np.argmax(np.convolve((sea**2).mean(1),np.ones(960),'same'))/sr;print("splash at",round(pk,2));put(S,sea,5.5-pk,.38);
gate=rd("sfx_gate.mp3")[:int(4.6*sr)];gate[-sr//2:]*=np.linspace(1,0,sr//2)[:,None];put(S,gate,11.2,1.5);put(S,gate,13.9,.9)
def add(s,at,v,pan=0):
    i=int(at*sr);s=s[:max(0,N-i)];S[i:i+len(s),0]+=s*v*(1-max(0,pan));S[i:i+len(s),1]+=s*v*(1+min(0,pan))
def whoosh(d,fc=1500):
    n=int(d*sr);F=np.fft.rfft(rng.standard_normal(n));f=np.fft.rfftfreq(n,1/sr);z=np.fft.irfft(F*np.exp(-((np.log(f+1)-np.log(fc))/.8)**2),n);u=np.linspace(0,1,n);z*=np.where(u<.6,(u/.6)**2.5,((1-u)/.4)**1.6);return z/np.abs(z).max()
def chime(f,d=1.1):
    u=np.arange(int(d*sr))/sr;return sum(a*np.sin(2*np.pi*f*h*u)*np.exp(-u*q) for h,a,q in((1,1,4.5),(2.01,.4,8),(3.9,.18,13)))*np.minimum(1,u*400)
P=[1047,1175,1319,1568,1760,2093,2349,2637]
def gl(at,v,fs=P):
    for i,f in enumerate(fs):add(chime(f),at+i*.05,v,i/len(fs)-.5)
for i,a in enumerate((.6,.85,1.1)):gl(a,.035,P[i:i+3])
for a in(2.4,6.2,8.0):add(whoosh(1.2,1100),a,.13)
add(whoosh(1.4,1100),12.8,.24)
TS=SC['TS'];BAR=SC['BAR'];F7=SC['F7'];b4=BAR/4
for i in range(24):add(chime(P[(i*3)%8]*(1 if i<12 else 1.5),.8),14.6+i*.1,.018+.0008*i,(-1)**i*.5)
gl(17.45,.06);add(whoosh(1.2,1000),20.9,.18);gl(22.4,.045);add(whoosh(1.0),TS-.4,.15)
for h,vr,vn,e in SC['hs']:add(whoosh(.9),TS+h+.35,.13);gl(TS+vn-.05,.04);[add(chime(f,.9),TS+h+.3+k*.06,.025,(-1)**k*.4) for k,f in enumerate((1047,1319,1568))]
for a,b,x,y in SC['duo']:add(whoosh(1.0),TS+x,.17);gl(TS+x+.55,.06);gl(TS+x+.95,.045,[p*1.5 for p in P])
for g,rows in enumerate(SC['rows']):
    for k,(r,n) in enumerate(rows):add(chime([1047,1175,1319,1568,1760,2093,2349,2637][k],.6),TS+n,.016,.3)
for a in [x[1] for x in SC['gs']]:add(whoosh(.8,900),TS+a-.1,.07)
add(whoosh(1.1),TE-.1,.16);gl(TE+1.0,.045)
S*=np.interp(T,[0,4.6,5.2,10.2,10.6,14.6,14.9,20,20.4],[1,1,.5,.5,1,1,.7,.7,1])[:,None].astype(np.float32)
S.tofile("ss.raw")
# one song: its own instrumental parts carry the opening and the top ranks; the singing enters with rank four
V=rd("nas5.mp3");B0=-0.069;q=lambda b:B0+b*BAR
def snap(a,b):
    n=sr//2;ref=V[int(a*sr)-n//2:int(a*sr)+n//2].mean(1);best=(-9,0)
    for d in range(-1200,1201,4):
        k=int(b*sr)+d;s=V[k-n//2:k+n//2].mean(1);c=float((ref*s).sum()/np.sqrt((ref**2).sum()*(s**2).sum()));best=max(best,(c,d))
    print('jump',round(a,2),round(b,2),best);return best[1]/sr if best[0]>.5 else 0
# (from bar, to bar): intro, interlude twice, second half of intro running straight into the verse, final chorus sung twice
segs=[(0,3),(0,8),(25,33),(25,33),(4,50),(42,55)]
at=F7-31*BAR;M=np.zeros((N,2),np.float32);X=.02
for a,b in segs:
    s=max(0,q(a)-X);e=min(len(V)/sr,q(b)+X);x=V[int(s*sr):int(e*sr)].copy();n=int(2*X*sr);r=np.sqrt(np.linspace(0,1,n))[:,None]
    if a>0:x[:n]*=r
    if b<54:x[-n:]*=r[::-1]
    print('seg',a,b,round(at,2));put(M,x,at-(X if a>0 else q(a)-s));at+=(b-a)*BAR
print('song bar 8 at',round(F7,2),'outro at',round(F7+51*BAR,2),'TE',TE)
du=[z for a,b,x,y in SC['duo'] for z in((TS+x,.6),(TS+x+.5,.95),(TS+y-.4,.95),(TS+y+.5,.6))]
kp=[(0,0),(1,.15),(4,.6),(7,.75),(14,.9),(17.2,.95),(17.7,.62),(TS,.6),*du,(F7-.6,.62),(F7+.2,1),(TE,1),(D-1.0,1),(D,0)]
M*=np.interp(T,*zip(*kp))[:,None].astype(np.float32);M.astype(np.float32).tofile("sm.raw")
SEA=[(0,4.95,.4),(8.7,12.16,10.35)]
def seg_files():
    # narration track: opening, corrected 'صعدت' line, ranks and names, closing
    B=np.zeros((N,2),np.float32)
    def pv(x,a,b,s,g=1):
        y=x[int(a*sr):int(b*sr)].copy()*g;f=int(.02*sr);y[:f]*=np.linspace(0,1,f)[:,None];y[-f:]*=np.linspace(1,0,f)[:,None];put(B,y,s)
    lv=lambda x:.11/np.sqrt((x[np.abs(x).max(1)>.02]**2).mean())
    a=rd("vo8a.mp3");n=rd("vo8n.mp3");o=rd("vo_thm.mp3")
    for p,q2,s in ((0,5.0,.15),(5.3,9.86,5.7),(10.0,12.3,10.6),(12.6,18.85,17.75),(18.88,21.6,24.05)):pv(a,p,q2,s,lv(a))
    for p,q2,s in SC['V']:pv(n,p,q2,s,lv(n)*1.05)
    pv(o,26.02,27.2,TE+2.2,lv(o));B.tofile("vo.raw")
seg_files()
R="-f f32le -ar 48000 -ac 2 -i".split()
out="thm8.wav"
fc=f"[1]highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.10,apad,atrim=0:{D},asplit[v1][v2];[2][v1]sidechaincompress=threshold=0.04:ratio=3.2:attack=60:release=450[md];[md][0][v2]amix=inputs=3:normalize=0,volume=1.05,alimiter=limit=0.83:level=0[x]"
subprocess.run(["ffmpeg","-nostdin","-v","error","-y",*R,"ss.raw",*R,"vo.raw",*R,"sm.raw","-filter_complex",fc,"-map","[x]","-t",str(D),out],check=True)
print([l.strip() for l in subprocess.run(["ffmpeg","-nostdin","-nostats","-hide_banner","-i",out,"-af","ebur128=peak=true:framelog=quiet","-f","null","-"],capture_output=True,text=True).stderr.splitlines() if "I: " in l or "Peak:" in l])
