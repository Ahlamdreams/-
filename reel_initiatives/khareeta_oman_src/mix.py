import json,subprocess,numpy as np
SR=44100
def rd(f):
    b=subprocess.run(['ffmpeg','-v','error','-i',f,'-ac','2','-ar',str(SR),'-f','f32le','-'],capture_output=True).stdout
    return np.frombuffer(b,np.float32).reshape(-1,2).copy()
W=json.load(open('wcards.json'));END=W['END'];N=int((END+.5)*SR)
V=np.zeros((N,2),np.float32);cache={}
for f,t0,t1,at in json.load(open('au.json')):
    if f not in cache:cache[f]=rd(f)
    x=cache[f][int(t0*SR):int(t1*SR)].copy();fd=int(.03*SR)
    x[:fd]*=np.linspace(0,1,fd)[:,None];x[-fd:]*=np.linspace(1,0,fd)[:,None]
    a=int(at*SR);n=min(len(x),N-a);V[a:a+n]+=x[:n]
M=rd('m3.mp3');M=M[:N] if len(M)>=N else np.r_[M,np.zeros((N-len(M),2),np.float32)]
env=np.abs(V).max(1);w=int(.25*SR);c=np.cumsum(np.r_[0,env]);sm=(c[w:]-c[:-w])/w;sm=np.r_[sm,np.zeros(N-len(sm))]
g=0.55-0.35*np.clip(sm/0.05,0,1);M*=(g/np.abs(M).max())[:,None]
fi=int(1.0*SR);M[:fi]*=np.linspace(0,1,fi)[:,None]
fo=int(3*SR);M[-fo:]*=np.linspace(1,0,fo)[:,None]
out=V+M;out/=max(1,np.abs(out).max()/0.95)
subprocess.run(['ffmpeg','-y','-v','error','-f','f32le','-ar',str(SR),'-ac','2','-i','-','-c:a','pcm_s16le','mmix.wav'],input=out.astype(np.float32).tobytes())
