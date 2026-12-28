import subprocess,numpy as np
sr=48000;D=66.9
x=np.frombuffer(subprocess.run("ffmpeg -v error -i mu_awael.mp3 -f f32le -ac 2 -ar 48000 -".split(),capture_output=True).stdout,np.float32).reshape(-1,2);m=x.mean(1)
hop=960;nf=8192;w=np.hanning(nf);F=np.array([np.log1p(50*np.abs(np.fft.rfft(m[i:i+nf]*w))[8:700]) for i in range(0,len(m)-nf,hop)])
F-=F.mean(1,keepdims=True);F/=np.linalg.norm(F,axis=1,keepdims=True)+1e-9
best=max(((F[e-25:e+25]*F[e+l-25:e+l+25]).sum(1).mean(),e,l) for l in range(int(6.8*50),int(8.4*50)) for e in range(36*50,int(51*50)))
print("splice",best[0],best[1]/50,best[2]/50);_,e,l=best;E=e*hop;c=(e+l)*hop
k=max(range(-1200,1200,4),key=lambda d:float(np.dot(m[E-2400:E+2400],m[c+d-2400:c+d+2400])));c+=k
n=int(.06*sr);f=np.linspace(0,1,n)[:,None];y=np.concatenate([x[:E],x[E:E+n]*np.sqrt(1-f)+x[c:c+n]*np.sqrt(f),x[c+n:]]);print("len",len(y)/sr)
y.astype(np.float32).tofile("t.raw");subprocess.run("ffmpeg -v error -y -f f32le -ar 48000 -ac 2 -i t.raw mu_awael_cut.wav".split())
S1=14.6;LS=S1+19.4;FS=LS+20.4
S=[(.2,5.78,.5),(5.88,13.76,6.4),(14.02,17.88,S1+.3),(17.98,21.8,S1+7.2),(21.9,25.72,S1+13.4),(25.82,32.29,LS+.3),(32.38,40,FS+.5)]
q=len(S);g=f"[1]aformat=channel_layouts=stereo:sample_rates=48000,asplit={q}"+"".join(f"[s{i}]" for i in range(q))+";"
for i,(a,b,t) in enumerate(S): g+=f"[s{i}]atrim={a}:{b},asetpts=PTS-STARTPTS,afade=t=in:d=0.02,afade=t=out:st={b-a-.05:.2f}:d=0.05,adelay={int(t*1000)}:all=1[d{i}];"
g+="".join(f"[d{i}]" for i in range(q))+f"amix=inputs={q}:normalize=0:duration=longest,highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.10,apad,atrim=0:{D},asplit[v1][v2];[0]volume=0.62,apad,atrim=0:{D}[m];[m][v1]sidechaincompress=threshold=0.05:ratio=2.6:attack=120:release=700[md];[md][v2]amix=inputs=2:normalize=0,volume=1.2,afade=t=out:st={D-1.2}:d=1.2,alimiter=limit=0.83:level=0[x]"
subprocess.run(["ffmpeg","-v","error","-y","-i","mu_awael_cut.wav","-i","vo_awael.mp3","-filter_complex",g,"-map","[x]","-t",str(D),"awael_mix.wav"])
