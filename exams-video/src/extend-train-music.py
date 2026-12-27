import subprocess,numpy as np
sr=48000;raw=subprocess.run("ffmpeg -v error -i mu_train.mp3 -f f32le -ac 2 -ar 48000 -".split(),capture_output=True).stdout
x=np.frombuffer(raw,np.float32).reshape(-1,2);m=x.mean(1)
hop=960;nf=8192;w=np.hanning(nf);F=np.array([np.log1p(50*np.abs(np.fft.rfft(m[i:i+nf]*w))[8:700]) for i in range(0,len(m)-nf,hop)])
F-=F.mean(1,keepdims=True);F/=np.linalg.norm(F,axis=1,keepdims=True)+1e-9
best=[]
for lag in range(int(3.7*50),int(5.0*50)):
    for e in range(int(20.2*50),int(22.6*50)):
        a=e-lag
        if a<int(16.2*50):continue
        best.append(((F[e-15:e+15]*F[a-15:a+15]).sum(1).mean(),e,lag))
best.sort(reverse=True);print(best[:4]);_,e,lag=best[0]
E=e*hop;c0=(e-lag)*hop;n=int(.05*sr)
sg=m[E-2400:E+2400];k=max(range(-1200,1200,4),key=lambda d:float(np.dot(sg,m[c0+d-2400:c0+d+2400])));c0+=k
f=np.linspace(0,1,n)[:,None];y=np.concatenate([x[:E],x[E:E+n]*np.sqrt(1-f)+x[c0:c0+n]*np.sqrt(f),x[c0+n:]])
print(E/sr,c0/sr,len(y)/sr);y[:].astype(np.float32).tofile("t.raw")
subprocess.run("ffmpeg -v error -y -f f32le -ar 48000 -ac 2 -i t.raw -t 28 mu_train_ext.wav".split())
