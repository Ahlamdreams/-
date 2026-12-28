import subprocess,numpy as np
from concurrent.futures import ThreadPoolExecutor
sr=48000;D=50.6
x=np.frombuffer(subprocess.run("ffmpeg -v error -i mu_awael.mp3 -f f32le -ac 2 -ar 48000 -".split(),capture_output=True).stdout,np.float32).reshape(-1,2)[int(3.4*sr):];m=x.mean(1)
hop=960;nf=8192;w=np.hanning(nf);F=np.array([np.log1p(50*np.abs(np.fft.rfft(m[i:i+nf]*w))[8:700]) for i in range(0,len(m)-nf,hop)])
F-=F.mean(1,keepdims=True);F/=np.linalg.norm(F,axis=1,keepdims=True)+1e-9
_,e,l=b=max(((F[e-25:e+25]*F[e+l-25:e+l+25]).sum(1).mean(),e,l) for l in range(int(19.8*50),int(21.4*50)) for e in range(16*50,int(40*50)));print(b)
E=e*hop;c=(e+l)*hop;c+=max(range(-1200,1200,4),key=lambda d:float(np.dot(m[E-2400:E+2400],m[c+d-2400:c+d+2400])));n=int(.06*sr);f=np.linspace(0,1,n)[:,None]
y=np.concatenate([x[:E],x[E:E+n]*np.sqrt(1-f)+x[c:c+n]*np.sqrt(f),x[c+n:]]);print(len(y)/sr);y.astype(np.float32).tofile("t5.raw");subprocess.run("ffmpeg -v error -y -f f32le -ar 48000 -ac 2 -i t5.raw mu_five.wav".split())
C=[(14.02,17.88,10.9),(17.98,21.8,17.4),(21.9,25.72,23),(28.58,32.27,28.7),(36.54,40,43.1)]
def go(a):
    i,(name,s,e2)=a;S=[(1,s,e2,.4)]+[(2,)+k for k in C];g="".join(f"[{k}]aformat=channel_layouts=stereo:sample_rates=48000[r{k}];" for k in(1,))+"[2]aformat=channel_layouts=stereo:sample_rates=48000,asplit=5"+"".join(f"[q{k}]" for k in range(1,6))+";"
    for k,(src,a0,b0,t) in enumerate(S):g+=f"[{'r1' if k==0 else 'q%d'%k}]atrim={a0}:{b0},asetpts=PTS-STARTPTS,loudnorm=I=-16:TP=-2,aresample=48000,afade=t=in:d=0.02,afade=t=out:st={b0-a0-.05:.2f}:d=0.05,adelay={int(t*1000)}:all=1[d{k}];"
    g+="".join(f"[d{k}]" for k in range(6))+f"amix=inputs=6:normalize=0:duration=longest,highpass=f=80,aecho=1:0.95:60:0.10,apad,atrim=0:{D},asplit[v1][v2];[0]volume=0.62,afade=t=in:d=0.6,apad,atrim=0:{D}[m];[m][v1]sidechaincompress=threshold=0.05:ratio=2.6:attack=120:release=700[md];[md][v2]amix=inputs=2:normalize=0,volume=1.2,afade=t=out:st={D-1.2}:d=1.2,alimiter=limit=0.83:level=0[x]"
    subprocess.run(["ffmpeg","-nostdin","-v","error","-y","-i","mu_five.wav","-i","vo_five.mp3","-i","vo_awael.mp3","-filter_complex",g,"-map","[x]","-t",str(D),f"five_{name}.wav"],check=True)
    r=subprocess.run(f"ffmpeg -nostdin -nostats -hide_banner -i five_{name}.wav -af ebur128=peak=true:framelog=quiet -f null -",shell=True,capture_output=True,text=True).stderr;return name+" "+" ".join(l.strip() for l in r.split("\n") if "I: " in l or "Peak:" in l)
N=[("balloons",.1,9.1),("stars",9.27,17.52),("book",17.67,25.52),("roses",25.78,33.06),("castle",33.18,41.44)]
print("\n".join(ThreadPoolExecutor(3).map(go,enumerate(N))))
