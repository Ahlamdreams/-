# A: opening narration + original nasheed.  B: full narration + effects, no music (a licensed track is added in-app).
import subprocess,json,numpy as np
SC=json.load(open('sched.json'))
sr=48000;D=97.2;N=int(D*sr);rng=np.random.default_rng(7);T=np.arange(N)/sr
def rd(f):return np.frombuffer(subprocess.run(f"ffmpeg -v error -i {f} -f f32le -ac 2 -ar 48000 -".split(),capture_output=True).stdout,np.float32).reshape(-1,2).copy()
def put(B,x,at,g=1):
    i=int(at*sr);x=x[:max(0,N-i)];B[i:i+len(x)]+=x*g
S=np.zeros((N,2),np.float32)
sea=rd("sfx_sea.mp3");n=int(1.4*sr);u=np.linspace(0,1,n)
low=np.fft.irfft(np.fft.rfft(rng.standard_normal(6*sr))*np.exp(-(np.fft.rfftfreq(6*sr,1/sr)/170)**2),6*sr);low/=np.abs(low).max()
bed=np.stack([low,np.roll(low,900)],1)*np.interp(np.arange(6*sr)/sr,[0,.8,4.4,5.4,6],[0,.22,.3,.1,0])[:,None];put(S,bed.astype(np.float32),0)
pk=np.argmax(np.convolve((sea**2).mean(1),np.ones(960),'same'))/sr;print("splash at",round(pk,2));put(S,sea,5.35-pk,1.15)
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
TS=21.2
for h,vr,vn,e in SC['hs']:add(whoosh(.9),TS+h+.35,.13);gl(TS+vn,.045);[add(chime(f,.9),TS+h+.3+i*.06,.025,(-1)**i*.4) for i,f in enumerate((1047,1319,1568))]
add(whoosh(1.0),21.1,.15);add(whoosh(1.1),89.1,.16);gl(16.3,.045);gl(90.4,.045)
for i,r in enumerate(SC['rowt']):add(whoosh(.55,900),r,.10,.3);add(chime([784,880,1047,1175][i%4]),r+.40,.06,.3)
for n in SC['names'][:11]:gl(n,.02,P[2:6])
for a in (58.0,75.0,88.9):add(whoosh(1.0,800),a,.13)
S*=np.interp(T,[0,5.8,5.95,10.2,10.4],[1,1,.45,.45,1])[:,None].astype(np.float32)
S.tofile("ss.raw")
# song: sung verse, then its own instrumental under the names (looped on 12- and 7-bar jumps), then the sung ending
V=rd("nasheed.mp3");I=rd("nas_inst.wav");o0=4.5
def xc(a,b):  # refine a jump to the sample by correlating 0.5 s around it
    n=sr//2;ref=I[int(a*sr)-n//2:int(a*sr)+n//2].mean(1);best=(-9,0)
    for d in range(-720,721,6):
        k=int(b*sr)+d;s=I[k-n//2:k+n//2].mean(1);c=float((ref*s).sum()/np.sqrt((ref**2).sum()*(s**2).sum()));best=max(best,(c,d))
    print('jump',a,b,best);return b+(best[1]/sr if best[0]>.4 else 0)
A=41.35;b1=xc(A,A-27.69);b2=xc(A,A-16.15)
segs=[(V,0,16.55),(I,16.55,A),(I,b1,A),(I,b2,A),(V,A,49.95)]
M=np.zeros((N,2),np.float32);at=o0;X=.03
for src,a,b in segs:
    x=src[int(max(0,a-X)*sr):int((b+X)*sr)].copy();n=int(2*X*sr);r=np.sqrt(np.linspace(0,1,n))[:,None]
    if a>0:x[:n]*=r
    x[-n:]*=r[::-1]
    if src is I and a<16:x*=np.interp(np.arange(len(x))/sr+a,[0,25,28],[1.7,1.7,1])[:,None]
    elif src is I:x*=np.interp(np.arange(len(x))/sr+a,[0,25,28],[1.5,1.5,1])[:,None]
    print('seg',round(at,2),round(at+b-a,2));put(M,x.astype(np.float32),at-(X if a>0 else 0));at+=b-a
M*=np.interp(T,[0,4.5,5,13,14,21,22,88.6,89.6,D-1.2,D],[0,0,.8,.85,1.05,1.05,.64,.64,1.05,1.05,0])[:,None];M.astype(np.float32).tofile("sm.raw")
SEA=[(0,4.95,.4),(8.7,12.16,10.35)]
def seg_files():
    # narration track: opening, corrected 'صعدت' line, ranks and names, closing
    B=np.zeros((N,2),np.float32)
    def pv(x,a,b,s,g=1):
        y=x[int(a*sr):int(b*sr)].copy()*g;f=int(.02*sr);y[:f]*=np.linspace(0,1,f)[:,None];y[-f:]*=np.linspace(1,0,f)[:,None];put(B,y,s)
    lv=lambda x:.11/np.sqrt((x[np.abs(x).max(1)>.02]**2).mean())
    a=rd("vo_sea.mp3");r=rd("vo_rise.mp3");n=rd("vo_names.mp3");o=rd("vo_thm.mp3")
    pv(a,0,4.95,.4,lv(a));pv(r,0,2.3,5.95,lv(r)*1.12);pv(r,2.66,4.7,8.2,lv(r));pv(a,8.7,12.16,10.35,lv(a))
    for p,q2,s in SC['V']:pv(n,p,q2,s,lv(n))
    pv(o,26.02,27.2,94.5,lv(o));B.tofile("vo.raw")
seg_files()
R="-f f32le -ar 48000 -ac 2 -i".split()
out="thm4.wav"
fc=f"[1]highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.10,apad,atrim=0:{D},asplit[v1][v2];[2][v1]sidechaincompress=threshold=0.04:ratio=3.2:attack=60:release=450[md];[md][0][v2]amix=inputs=3:normalize=0,volume=1.05,alimiter=limit=0.83:level=0[x]"
subprocess.run(["ffmpeg","-nostdin","-v","error","-y",*R,"ss.raw",*R,"vo.raw",*R,"sm.raw","-filter_complex",fc,"-map","[x]","-t",str(D),out],check=True)
print([l.strip() for l in subprocess.run(["ffmpeg","-nostdin","-nostats","-hide_banner","-i",out,"-af","ebur128=peak=true:framelog=quiet","-f","null","-"],capture_output=True,text=True).stderr.splitlines() if "I: " in l or "Peak:" in l])
