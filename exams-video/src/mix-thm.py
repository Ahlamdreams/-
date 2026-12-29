import subprocess,numpy as np
sr=48000;D=47.6;N=int(D*sr);rng=np.random.default_rng(5)
m=np.frombuffer(subprocess.run("ffmpeg -v error -i mu_thm.mp3 -f f32le -ac 2 -ar 48000 -".split(),capture_output=True).stdout,np.float32).reshape(-1,2)
x=m.mean(1);e=np.array([np.sqrt((x[i:i+960]**2).mean()) for i in range(0,len(x)-960,480)])
k=max(range(2170,2260),key=lambda i:e[i+1:i+10].mean()-e[i-10:i].mean());print("climax",k/100)
# land the climax on the first-place reveal; the opening uses the piece's own intro
off=23.1-k/100;M=np.zeros((N,2),np.float32);o=int(off*sr);n=min(len(m),N-o);M[o:o+n]=m[:n];t=np.arange(N)/sr
M*=(.60*np.interp(t,[0,off,off+.05,4.6,5.5,9,10,D-1.2,D],[0,0,1,1.15,1.75,1.6,1.05,1,.0]))[:,None]
S=np.zeros((N,2),np.float32)
def add(s,at,v,pan=0):
    i=int(at*sr);s=s[:max(0,N-i)];S[i:i+len(s),0]+=s*v*(1-max(0,pan));S[i:i+len(s),1]+=s*v*(1+min(0,pan))
def whoosh(d,fc=1500):
    n=int(d*sr);F=np.fft.rfft(rng.standard_normal(n));f=np.fft.rfftfreq(n,1/sr);z=np.fft.irfft(F*np.exp(-((np.log(f+1)-np.log(fc))/.8)**2),n);u=np.linspace(0,1,n);z*=np.where(u<.6,(u/.6)**2.5,((1-u)/.4)**1.6);return z/np.abs(z).max()
def chime(f,d=1.1):
    u=np.arange(int(d*sr))/sr;return sum(a*np.sin(2*np.pi*f*h*u)*np.exp(-u*q) for h,a,q in((1,1,4.5),(2.01,.4,8),(3.9,.18,13)))*np.minimum(1,u*400)
def gliss(at,fs,v,st=.05):
    for i,f in enumerate(fs):add(chime(f),at+i*st,v,(i/len(fs)-.5))
P=[1047,1175,1319,1568,1760,2093,2349,2637]
add(whoosh(1.5,1100),4.2,.26);gliss(5.45,P,.055)
for c in(9.5,13.4,18,22.7,28.7,39.8):add(whoosh(.9),c-.1,.15)
for at in(13.85,18.45,23.2,43.3):gliss(at,P,.05)
for r in range(11):add(chime([784,880,1047,1175,1319,1568][r%6] if r<6 else [880,1047,1175,1319,1568][r-6]),30.7+r*.5,.06,.3)
M.tofile("tm.raw");S.tofile("ts.raw")
G=[(.44,5.05,.5),(5.38,8.2,5.75),(8.46,12.0,9.85),(12.12,13.78,13.85),(14.08,15.46,18.45),(15.55,17.3,23.1),(17.4,22.55,29.0),(22.68,25.95,40.2),(26.02,27.2,43.25)];q=len(G)
fc=f"[2]aformat=channel_layouts=stereo:sample_rates=48000,asplit={q}"+"".join(f"[q{i}]" for i in range(q))+";"
for i,(a,b,s) in enumerate(G):fc+=f"[q{i}]atrim={a}:{b},asetpts=PTS-STARTPTS,afade=t=in:d=0.02,afade=t=out:st={b-a-.05:.2f}:d=0.05,adelay={int(s*1000)}:all=1[d{i}];"
fc+="".join(f"[d{i}]" for i in range(q))+f"amix=inputs={q}:normalize=0:duration=longest,highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.11,apad,atrim=0:{D},asplit[v1][v2];[0][v1]sidechaincompress=threshold=0.045:ratio=3.2:attack=80:release=500[md];[md][1][v2]amix=inputs=3:normalize=0,volume=1.1,alimiter=limit=0.83:level=0[x]"
R="-f f32le -ar 48000 -ac 2 -i".split();subprocess.run(["ffmpeg","-nostdin","-v","error","-y",*R,"tm.raw",*R,"ts.raw","-i","vo_thm.mp3","-filter_complex",fc,"-map","[x]","-t",str(D),"thm.wav"],check=True)
