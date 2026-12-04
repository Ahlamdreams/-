import json,subprocess,numpy as np,sys
SR=44100
def rd(f):
    b=subprocess.run(['ffmpeg','-v','error','-i',f,'-ac','2','-ar',str(SR),'-f','f32le','-'],capture_output=True).stdout
    return np.frombuffer(b,np.float32).reshape(-1,2).copy()
END=json.load(open('wcards.json'))['END'];N=int((END+.5)*SR)
V=np.zeros((N,2),np.float32);cache={}
for f,t0,t1,at in json.load(open('au.json')):
    if f not in cache:cache[f]=rd(f)
    x=cache[f][int(t0*SR):int(t1*SR)].copy();fd=int(.03*SR)
    x[:fd]*=np.linspace(0,1,fd)[:,None];x[-fd:]*=np.linspace(1,0,fd)[:,None]
    a=int(at*SR);n=min(len(x),N-a);V[a:a+n]+=x[:n]
M=rd(sys.argv[1])[:N]
if len(M)<N:M=np.vstack([M,np.zeros((N-len(M),2),np.float32)])
env=np.abs(V).max(1);w=int(.25*SR);c=np.cumsum(np.r_[0,env]);sm=(c[w:]-c[:-w])/w;sm=np.r_[sm,np.full(N-len(sm),0)]
sm=np.convolve(sm,np.ones(w)/w,'same')
g=0.55-0.33*np.clip(sm/0.05,0,1)
M*=g[:,None]/max(1e-6,np.abs(M).max())
fo=int(2.5*SR);M[-fo:]*=np.linspace(1,0,fo)[:,None]
out=V*1.0+M;out/=max(1,np.abs(out).max()/0.95)
subprocess.run(['ffmpeg','-y','-v','error','-f','f32le','-ar',str(SR),'-ac','2','-i','-','-c:a','pcm_s16le','wmix.wav'],input=out.astype(np.float32).tobytes())
