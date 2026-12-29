# A: opening narration + original nasheed.  B: full narration + effects, no music (a licensed track is added in-app).
import subprocess,numpy as np
sr=48000;D=54.4;N=int(D*sr);rng=np.random.default_rng(7);T=np.arange(N)/sr
def rd(f):return np.frombuffer(subprocess.run(f"ffmpeg -v error -i {f} -f f32le -ac 2 -ar 48000 -".split(),capture_output=True).stdout,np.float32).reshape(-1,2).copy()
def put(B,x,at,g=1):
    i=int(at*sr);x=x[:max(0,N-i)];B[i:i+len(x)]+=x*g
S=np.zeros((N,2),np.float32)
sea=rd("sfx_sea.mp3");n=int(1.4*sr);u=np.linspace(0,1,n)
low=np.fft.irfft(np.fft.rfft(rng.standard_normal(6*sr))*np.exp(-(np.fft.rfftfreq(6*sr,1/sr)/170)**2),6*sr);low/=np.abs(low).max()
bed=np.stack([low,np.roll(low,900)],1)*np.interp(np.arange(6*sr)/sr,[0,.8,4.4,5.4,6],[0,.22,.3,.1,0])[:,None];put(S,bed.astype(np.float32),0)
pk=np.argmax(np.convolve((sea**2).mean(1),np.ones(960),'same'))/sr;print("splash at",round(pk,2));put(S,sea,5.5-pk,1.6)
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
H=(20,25,28.4,31.8,35.2)
for h in H[:4]:add(whoosh(.9),h+.55,.14);gl(h+1.5,.05);[add(chime(f,.9),h+.45+i*.06,.03,(-1)**i*.4) for i,f in enumerate((1047,1319,1568))]
add(whoosh(1.0),19.9,.16);add(whoosh(1.1),48.3,.17)
for a in(16.3,35.5,49.6):gl(a,.045)
for n in range(10):add(chime([784,880,1047,1175,1319,1568,880,1047,1175,1319][n]),36.0+n*1.06,.05,.4*(-1)**n)
S.tofile("ss.raw")
M=np.zeros((N,2),np.float32);put(M,rd("nD.mp3"),4.5);M*=np.interp(T,[0,4.5,5,13,14,D-1,D],[0,0,.9,.9,1,1,0])[:,None];M.astype(np.float32).tofile("sm.raw")
SEA=[(0,4.95,.4),(5.18,8.62,6.35),(8.7,12.16,9.95)]
OLD=[(5.38,8.2,16.3),(22.68,25.95,48.9),(26.02,27.2,52.3)]
END=[(26.02,27.2,50.6)]
R="-f f32le -ar 48000 -ac 2 -i".split()
def mix(out,olds,music):
    fc="[1]aformat=channel_layouts=stereo:sample_rates=48000,asplit=3[a0][a1][a2];";L=[]
    if olds:fc+=f"[2]aformat=channel_layouts=stereo:sample_rates=48000,asplit={len(olds)}"+"".join(f"[b{i}]" for i in range(len(olds)))+";"
    for p,G in(("a",SEA),("b",olds)):
        for i,(a,b,s) in enumerate(G):fc+=f"[{p}{i}]atrim={a}:{b},asetpts=PTS-STARTPTS,afade=t=in:d=0.02,afade=t=out:st={b-a-.05:.2f}:d=0.05,adelay={int(s*1000)}:all=1[{p}x{i}];";L.append(f"[{p}x{i}]")
    fc+="".join(L)+f"amix=inputs={len(L)}:normalize=0:duration=longest,highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.11,apad,atrim=0:{D}"
    if music:fc+=f",asplit[v1][v2];[3][v1]sidechaincompress=threshold=0.045:ratio=3:attack=80:release=400[md];[md][0][v2]amix=inputs=3:normalize=0,volume=1.1,alimiter=limit=0.83:level=0[x]"
    else:fc+="[v];[0][v]amix=inputs=2:normalize=0,alimiter=limit=0.83:level=0[x]"
    subprocess.run(["ffmpeg","-nostdin","-v","error","-y",*R,"ss.raw","-i","vo_sea.mp3","-i","vo_thm.mp3",*R,"sm.raw","-filter_complex",fc,"-map","[x]","-t",str(D),out],check=True)
    print(out,[l.strip() for l in subprocess.run(["ffmpeg","-nostdin","-nostats","-hide_banner","-i",out,"-af","ebur128=peak=true:framelog=quiet","-f","null","-"],capture_output=True,text=True).stderr.splitlines() if "I: " in l or "Peak:" in l])
mix("thm3-nasheed.wav",END,1)
