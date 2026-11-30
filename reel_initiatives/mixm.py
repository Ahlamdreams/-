import sys,json,wave,numpy as np
spec=json.load(open(sys.argv[1]));V=float(sys.argv[2]);out=sys.argv[3]
sr=44100;ins=spec['inserts'];T=spec['dur']+sum(i['d'] for i in ins);N=int(sr*T)
def rd(p):
    w=wave.open(p);x=np.frombuffer(w.readframes(w.getnframes()),'<i2').reshape(-1,2)/32768.;w.close();return x
v=rd('voice.wav');v=v/np.abs(v).max()*.92;m=rd('music.wav')
while len(m)<N+sr*2:
    xf=int(sr*1.5);seg=m[int(sr*4):];a=m[-xf:]*np.linspace(1,0,xf)[:,None];b=seg[:xf]*np.linspace(0,1,xf)[:,None];m=np.vstack([m[:-xf],a+b,seg[xf:]])
m=m[:N];vt=np.zeros((N,2))
# place base voice piecewise with shifts
bounds=[0]+[i['ti'] for i in ins]+[1e9];shift=0
for k in range(len(bounds)-1):
    a0,a1=bounds[k],bounds[k+1]
    s0=int(sr*max(0,a0-V));s1=int(sr*max(0,min(a1-V,len(v)/sr)))
    if s1>s0:
        o=int(sr*(max(a0,V)+shift));seg=v[s0:s1];L=min(len(seg),N-o)
        if L>0: vt[o:o+L]+=seg[:L]
    if k<len(ins): 
        iv=rd(ins[k]['vo']);iv=iv/np.abs(iv).max()*.92;o=int(sr*(ins[k]['ti']+shift+ins[k]['off']));L=min(len(iv),N-o);vt[o:o+L]+=iv[:L]
        shift+=ins[k]['d']
e=np.abs(vt).mean(1);k=int(sr*.3);c=np.cumsum(np.insert(e,0,0));e=(c[k:]-c[:-k])/k;e=np.concatenate([e,np.zeros(N-len(e))]);e=np.minimum(1,e/0.02)
g=.95-.67*e;c=np.cumsum(np.insert(g,0,0));k2=int(sr*.25);g2=(c[k2:]-c[:-k2])/k2;g=np.concatenate([g2,np.full(N-len(g2),g2[-1])])
t=np.arange(N)/sr;g*=np.minimum(1,(T-t)/2.0).clip(0,1)
mix=m/np.abs(m).max()*.9*g[:,None]+vt;mix/=max(1,np.abs(mix).max()/.97)
w=wave.open(out,'wb');w.setnchannels(2);w.setsampwidth(2);w.setframerate(sr);w.writeframes((mix*32767).astype('<i2').tobytes());w.close();print('ok',T)
