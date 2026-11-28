# python3 mixw.py voice.wav music.wav V Ti D origDur out.wav [musicStretch]
import sys, wave, numpy as np
voice,music,V,Ti,D,od,out=sys.argv[1],sys.argv[2],float(sys.argv[3]),float(sys.argv[4]),float(sys.argv[5]),float(sys.argv[6]),sys.argv[7]
sr=44100;T=od+D;N=int(sr*T)
def rd(p):
    w=wave.open(p);x=np.frombuffer(w.readframes(w.getnframes()),'<i2').reshape(-1,2)/32768.;w.close();return x
v=rd(voice);v=v/np.abs(v).max()*.92
m=rd(music)
if len(m)<N:
    # loop-extend music tail with crossfade
    need=N-len(m)+sr*2;seg=m[int(sr*10):int(sr*10)+need]
    xf=int(sr*1.5);a=m[-xf:]*np.linspace(1,0,xf)[:,None];b=seg[:xf]*np.linspace(0,1,xf)[:,None]
    m=np.vstack([m[:-xf],a+b,seg[xf:]])
m=m[:N]
# voice placed with gap inserted at Ti
vt=np.zeros((N,2));cut=int(sr*(Ti-V));i0=int(sr*V)
p1=v[:max(0,cut)];vt[i0:i0+len(p1)]+=p1[:max(0,min(len(p1),N-i0))]
p2=v[max(0,cut):];j0=int(sr*(Ti+D));L=min(len(p2),N-j0)
if L>0: vt[j0:j0+L]+=p2[:L]
# ducking from voice energy
e=np.abs(vt).mean(1);k=int(sr*.35);e=np.convolve(e,np.ones(k)/k,'same');e=np.minimum(1,e/0.02)
g=.95-.67*e
k2=int(sr*.25);g=np.convolve(g,np.ones(k2)/k2,'same')
t=np.arange(N)/sr;g*=np.minimum(1,(T-t)/2.0).clip(0,1)
m=m/np.abs(m).max()*.9*g[:,None]
mix=m+vt;mix/=max(1,np.abs(mix).max()/.97)
w=wave.open(out,'wb');w.setnchannels(2);w.setsampwidth(2);w.setframerate(sr);w.writeframes((mix*32767).astype('<i2').tobytes());w.close()
print('ok',T)
