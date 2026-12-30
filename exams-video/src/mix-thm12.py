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
    v*=.3
    for i,f in enumerate(fs):add(chime(f),at+i*.05,v,i/len(fs)-.5)
for i,a in enumerate((.6,.85,1.1)):gl(a,.035,P[i:i+3])
for a in(2.4,6.2,8.0):add(whoosh(1.2,1100),a,.13)
add(whoosh(1.4,1100),12.8,.24)
TS=SC['TS'];BAR=SC['BAR'];F7=SC['F7'];b4=BAR/4
for i in range(24):add(chime(P[(i*3)%8]*(1 if i<12 else 1.5),.8),14.6+i*.1,.018+.0008*i,(-1)**i*.5)
gl(17.45,.06);add(whoosh(1.2,1000),20.9,.18);gl(22.4,.045);add(whoosh(1.0),TS-.4,.15)
for h,vr,vn,e in SC['hs']:add(whoosh(.9),TS+h+.35,.13);gl(TS+vn-.05,.04);[add(chime(f,.9),TS+h+.3+k*.06,.025,(-1)**k*.4) for k,f in enumerate((1047,1319,1568))]
for a,b,x,y in SC['duo']:add(whoosh(1.0),TS+x,.17);gl(TS+x+.55,.06);gl(TS+x+.95,.045,[p*1.5 for p in P])
for a in [x[1] for x in SC['gs']]:add(whoosh(.8,900),TS+a-.1,.07)
add(whoosh(1.5,900),F7-1.45,.3);add(whoosh(1.1),TE-.1,.16);gl(TE+1.0,.045)
S*=np.interp(T,[0,4.6,5.2,10.2,10.6,14.6,14.9,20,20.4],[1,1,.5,.5,1,1,.7,.7,1])[:,None].astype(np.float32)
S.tofile("ss.raw")
# one song: its own instrumental parts carry the opening and the top ranks; the singing enters with rank four
V=rd("nas7s.wav");M=np.zeros((N,2),np.float32);G=60/118.0*4*118.0/117.05;DB=17.36*118.0/117.05
# vocal-free bed: the stereo sides plus the lows, for every place where the narrator speaks
ff=np.fft.rfftfreq(len(V),1/sr);md=V.mean(1);sd=(V[:,0]-V[:,1])/2;lowm=np.fft.irfft(np.fft.rfft(md)*np.exp(-(ff/190)**4),len(V)).astype(np.float32)
K=.75*np.stack([sd*1.5+lowm,np.roll(sd,-int(.011*sr))*-1.5+lowm],1).astype(np.float32)
def seg(Y,a,b,at,g=1,fi=.4,fo=.4):
    s=max(0,a-fi/2);e=min(len(V)/sr,b+fo/2);x=Y[int(s*sr):int(e*sr)].copy()*g;n=int(fi*sr);x[:n]*=np.sqrt(np.linspace(0,1,n))[:,None];n=int(fo*sr);x[-n:]*=np.sqrt(np.linspace(1,0,n))[:,None]
    t=at-(a-s)
    if t<0:x=x[int(-t*sr):];t=0
    put(M,x,t);print('seg',round(a,2),round(b,2),'at',round(at,2))
O=3.3;E0=F7-18*BAR
seg(K,5.9,10.2,0,1.5);seg(K,1.0,9.6,4.3,1.5);seg(V,9.6,14.2,12.9,1.25,.3,.6)
seg(K,14.3-9.0,14.3,17.5,1.5);seg(K,5.4,5.4+E0-26.5,26.5,1.5)
for n in range(6):a=DB+(28 if n%2 else 8)*BAR;seg(K,a,a+3*BAR,E0+n*3*BAR,.95,.04,.04 if n<5 else .3)
seg(V,DB-.32,len(V)/sr,F7-.32,.85,.05,.05);print('first word',round(F7-DB+17.1*118/117.05,2),'last word ends',round(F7-DB+126.1*118/117.05,2))
du=[z for a,b,x,y in SC['duo'] for z in((TS+x,.6),(TS+x+.5,.95),(TS+y-.4,.95),(TS+y+.5,.6))]
kp=[(0,0),(.6,.8),(12.7,.8),(13.1,1),(17,1),(17.6,.7),(TS,.6),*du,(F7-.7,.6),(F7-.35,1),(D-.4,1),(D,0)]
M*=np.interp(T,*zip(*kp))[:,None].astype(np.float32);M.astype(np.float32).tofile("sm.raw")
SEA=[(0,4.95,.4),(8.7,12.16,10.35)]
def seg_files():
    # narration track: opening, corrected 'صعدت' line, ranks and names, closing
    B=np.zeros((N,2),np.float32)
    def pv(x,a,b,s,g=1):
        y=x[int(a*sr):int(b*sr)].copy()*g;f=int(.02*sr);y[:f]*=np.linspace(0,1,f)[:,None];y[-f:]*=np.linspace(1,0,f)[:,None];put(B,y,s)
    lv=lambda x:.11/np.sqrt((x[np.abs(x).max(1)>.02]**2).mean())
    a=rd("vo8a.mp3");n=rd("vo8n.mp3");h=rd("vo9h.mp3");o=rd("vo_thm.mp3")
    for p,q2,s in ((0,5.0,.15),(5.3,9.86,5.7),(10.0,12.3,10.6),(12.6,18.85,17.75),(18.88,21.6,24.05)):pv(a,p,q2,s,lv(a))
    pv(h,5.06,6.36,SC['V'][0][2]+.03,lv(h)*1.05);nh=rd('name_h.mp3');pv(nh,0,len(nh)/sr,SC['V'][1][2]+.06,lv(nh)*1.05)
    for p,q2,s in SC['V'][2:]:pv(n,p,q2,s,lv(n)*1.05)
    pv(o,26.02,27.2,174.35,lv(o));B.tofile("vo.raw")
seg_files()
R="-f f32le -ar 48000 -ac 2 -i".split()
out="thm12.wav"
fc=f"[1]highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.10,apad,atrim=0:{D},asplit[v1][v2];[2][v1]sidechaincompress=threshold=0.04:ratio=3.2:attack=60:release=450[md];[md][0][v2]amix=inputs=3:normalize=0,volume=1.05,alimiter=limit=0.83:level=0[x]"
subprocess.run(["ffmpeg","-nostdin","-v","error","-y",*R,"ss.raw",*R,"vo.raw",*R,"sm.raw","-filter_complex",fc,"-map","[x]","-t",str(D),out],check=True)
print([l.strip() for l in subprocess.run(["ffmpeg","-nostdin","-nostats","-hide_banner","-i",out,"-af","ebur128=peak=true:framelog=quiet","-f","null","-"],capture_output=True,text=True).stderr.splitlines() if "I: " in l or "Peak:" in l])
