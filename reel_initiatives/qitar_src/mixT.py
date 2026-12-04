import json,subprocess,numpy as np
SR=44100
def rd(f):
    b=subprocess.run(['ffmpeg','-v','error','-i',f,'-ac','2','-ar',str(SR),'-f','f32le','-'],capture_output=True).stdout
    return np.frombuffer(b,np.float32).reshape(-1,2).copy()
W=json.load(open('wcards.json'));C=W['cards'];END=W['END'];N=int((END+.5)*SR)
card=lambda kind,k:[c for c in C if c['kind']==kind and c.get('k')==k][0]
V=np.zeros((N,2),np.float32);cache={}
for f,t0,t1,at in json.load(open('au.json')):
    if f not in cache:cache[f]=rd(f)
    x=cache[f][int(t0*SR):int(t1*SR)].copy();fd=int(.03*SR)
    x[:fd]*=np.linspace(0,1,fd)[:,None];x[-fd:]*=np.linspace(1,0,fd)[:,None]
    a=int(at*SR);n=min(len(x),N-a);V[a:a+n]+=x[:n]
M=rd('m3.mp3')[:N]
env=np.abs(V).max(1);w=int(.25*SR);c=np.cumsum(np.r_[0,env]);sm=(c[w:]-c[:-w])/w;sm=np.r_[sm,np.zeros(N-len(sm))]
g=0.5-0.32*np.clip(sm/0.05,0,1);M*=(g/np.abs(M).max())[:,None]
# speed envelope
def eio(x):x=np.clip(x,0,1);return np.where(x<.5,4*x**3,1-(-2*x+2)**3/2)
t=np.arange(N)/SR;vf=np.ones(N)
for k in range(4):
    a=card('dayA',k)['t0'];b=card('dayB',k)['t0'];cm=card('com',k);e=cm['t0']+cm['dur']+.4
    m=(t>=a)&(t<b);vf[m]=1-eio((t[m]-a)/(b-a))
    m=(t>=b)&(t<e);vf[m]=0
    m=(t>=e)&(t<e+1.6);vf[m]=.03+.97*eio((t[m]-e)/1.6)
cl=rd('clack.mp3');L=len(cl);xf=int(.15*SR)
loop=cl.copy();loop[:xf]*=np.linspace(0,1,xf)[:,None];loop[-xf:]*=np.linspace(1,0,xf)[:,None]
CL=np.zeros((N,2),np.float32);step=L-xf
for s in range(0,N,step):n=min(L,N-s);CL[s:s+n]+=loop[:n]
CL*=(0.10*vf/max(1e-6,np.abs(cl).max()))[:,None]
HN=rd('horn.mp3');HN*=0.22/np.abs(HN).max()
for k in range(4):
    cm=card('com',k)
    for at in (card('dayB',k)['t0']-1.3,cm['t0']+cm['dur']+.3):
        a=int(at*SR);n=min(len(HN),N-a);V[a:a+n]+=HN[:n]
fo=int(2.5*SR);M[-fo:]*=np.linspace(1,0,fo)[:,None];CL[-fo:]*=np.linspace(1,0,fo)[:,None]
out=V+M+CL;out/=max(1,np.abs(out).max()/0.95)
subprocess.run(['ffmpeg','-y','-v','error','-f','f32le','-ar',str(SR),'-ac','2','-i','-','-c:a','pcm_s16le','tmix.wav'],input=out.astype(np.float32).tobytes())
