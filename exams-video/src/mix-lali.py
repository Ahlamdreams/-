import subprocess,numpy as np
sr=48000;D=21.2;HIT=12.2;N=int(D*sr);rng=np.random.default_rng(3)
def rd(a):return np.frombuffer(subprocess.run(a.split(),capture_output=True).stdout,np.float32).reshape(-1,2).copy()
m=rd("ffmpeg -v error -i mu_lali.mp3 -f f32le -ac 2 -ar 48000 -");x=m.mean(1);e=np.array([np.sqrt((x[i:i+960]**2).mean()) for i in range(0,len(x)-960,480)])
k=max(range(1185,1225),key=lambda i:e[i+1:i+8].mean()-e[i-8:i].mean());off=HIT-k/100;print("music hit",k/100,"shift",round(off,2))
M=np.zeros((N,2),np.float32);o=int(off*sr);n=min(len(m),N-o);M[o:o+n]=m[:n];t=np.arange(N)/sr
g=np.interp(t,[0,3.2,3.4,11.55,11.75,12.1,12.18,D-1,D],[2.0,1.5,1,1,.22,.22,1,1,0]);M*=.62*g[:,None]
# synthesized accents: whooshes on the whip-pans, booms on hits, rising chimes on the pearl's hops
S=np.zeros((N,2),np.float32)
def add(s,at,v,pan=0):
    i=int(at*sr);s=s[:max(0,N-i)];S[i:i+len(s),0]+=s*v*(1-max(0,pan));S[i:i+len(s),1]+=s*v*(1+min(0,pan))
def whoosh(d):
    n=int(d*sr);z=rng.standard_normal(n);F=np.fft.rfft(z);f=np.fft.rfftfreq(n,1/sr);F*=np.exp(-((np.log(f+1)-np.log(1300))/.8)**2);z=np.fft.irfft(F,n);u=np.linspace(0,1,n);z*=np.where(u<.6,(u/.6)**2.5,((1-u)/.4)**1.6);return z/np.abs(z).max()
def boom(d=1.1,f=46):
    u=np.arange(int(d*sr))/sr;return np.sin(2*np.pi*(f*u+34*(1-np.exp(-u*14))/14*1.6))*np.exp(-u*4.2)
def chime(f,d=.9):
    u=np.arange(int(d*sr))/sr;return sum(a*np.sin(2*np.pi*f*h*u)*np.exp(-u*q) for h,a,q in((1,1,5),(2.01,.45,8),(3.9,.2,13)))*np.minimum(1,u*400)
add(whoosh(1.0),.25,.30)
for a,p in((3.3,0),(4.2,-.5),(5.05,.5),(5.9,0),(7,.5),(11.35,0)):add(whoosh(.5),a-.3,.24,p)
for a,v in((3.3,.42),(4.2,.36),(5.05,.45),(10.0,.5),(HIT,.75)):add(boom(),a,v)
for a,f in((7.75,523),(8.45,659),(9.15,784),(10.0,1047),(10.0,1319)):add(chime(f),a,.17)
r=whoosh(.75)[::-1];add(whoosh(.8)*np.linspace(.2,1,int(.8*sr)),11.4,.3)
(M).astype(np.float32).tofile("lm.raw");S.astype(np.float32).tofile("ls.raw")
G=[(.1,3.08,.4),(3.22,5.22,3.45),(5.4,9.36,7.15),(9.47,11.4,12.25),(11.66,16.08,14.25),(16.27,16.96,18.95)];q=len(G)
fc=f"[2]aformat=channel_layouts=stereo:sample_rates=48000,asplit={q}"+"".join(f"[q{i}]" for i in range(q))+";"
for i,(a,b,s) in enumerate(G):fc+=f"[q{i}]atrim={a}:{b},asetpts=PTS-STARTPTS,afade=t=in:d=0.02,afade=t=out:st={b-a-.05:.2f}:d=0.05,volume={[1.6,1.15,1.1,1.1,1,1.2][i]},adelay={int(s*1000)}:all=1[d{i}];"
fc+="".join(f"[d{i}]" for i in range(q))+f"amix=inputs={q}:normalize=0:duration=longest,highpass=f=80,loudnorm=I=-14:TP=-2,aresample=48000,aecho=1:0.95:60:0.11,apad,atrim=0:{D},asplit[v1][v2];[0][v1]sidechaincompress=threshold=0.05:ratio=2.8:attack=80:release=450[md];[md][1][v2]amix=inputs=3:normalize=0,volume=1.05,afade=t=out:st={D-.6}:d=0.6,alimiter=limit=0.83:level=0[x]"
R="-f f32le -ar 48000 -ac 2 -i".split();subprocess.run(["ffmpeg","-nostdin","-v","error","-y",*R,"lm.raw",*R,"ls.raw","-i","vo_lali.mp3","-filter_complex",fc,"-map","[x]","-t",str(D),"lali.wav"],check=True)
