import numpy as np, wave, sys
SR=48000; DUR=float(sys.argv[1]); N=int(SR*DUR)
bpm=76; beat=60/bpm; bar=4*beat
def n2f(n): return 440*2**((n-69)/12)
# D minor progression: Dm Bb F C | Dm Bb Gm A
prog=[[50,53,57],[46,50,53],[53,57,60],[48,52,55],[50,53,57],[46,50,53],[43,46,50],[45,49,52]]
L=np.zeros(N);R=np.zeros(N); t=np.arange(N)/SR
def env(n,a,r):
    e=np.ones(n); a=int(a*SR); r=int(r*SR); a=min(a,n); e[:a]=np.linspace(0,1,a); 
    if r>0: e[-r:]*=np.linspace(1,0,r)
    return e
def add(buf,start,sig):
    s=int(start*SR); e=min(N,s+len(sig)); 
    if s<N: buf[s:e]+=sig[:e-s]
def lp(x,a):
    y=np.zeros_like(x); acc=0.0
    # vectorized one-pole via lfilter-like cumulative approach
    from itertools import accumulate
    return np.array(list(accumulate(x,lambda p,c:p+a*(c-p))))
# intensity curve: gentle start, build in middle, soft end
def inten(tt): 
    return np.clip(np.interp(tt,[0,8,20,DUR*0.55,DUR*0.8,DUR-6,DUR],[0.35,0.5,0.7,0.85,1.0,0.6,0.0]),0,1)
chord_len=2*bar; k=0; st=0.0
while st<DUR:
    ch=prog[k%len(prog)]; n=int((chord_len+2)*SR); tt=np.arange(n)/SR
    pad=np.zeros(n)
    for m in ch+[ch[0]-12]:
        f=n2f(m)
        for d in (-0.12,0,0.12):
            ff=f*2**(d/12)
            pad+=np.sin(2*np.pi*ff*tt)*0.6+np.sin(2*np.pi*2*ff*tt)*0.18+np.sin(2*np.pi*3*ff*tt)*0.07
    pad*=env(n,1.8,2.2)*0.018*(0.6+0.4*np.sin(2*np.pi*0.15*tt))
    add(L,st,pad); add(R,st,pad*0.95)
    # arpeggio plucks (8th notes)
    notes=[ch[0]+12,ch[1]+12,ch[2]+12,ch[1]+24,ch[2]+12,ch[1]+12,ch[0]+24,ch[2]+12]
    for i in range(int(chord_len/(beat/2))):
        f=n2f(notes[i%8]); m=int(1.6*SR); tq=np.arange(m)/SR
        s=(np.sin(2*np.pi*f*tq)+0.3*np.sin(2*np.pi*2*f*tq)+0.1*np.sin(2*np.pi*3*f*tq))*np.exp(-tq*3.2)
        s*=np.minimum(1,tq*400)*0.06
        p=st+i*beat/2; g=inten(p)
        pan=0.5+0.3*np.sin(i)
        add(L,p,s*g*(1-pan)*2*(1 if p>4 else p/4)); add(R,p,s*g*pan*2*(1 if p>4 else p/4))
    # low drum on beats 1 & 3 in build section
    for b in range(int(chord_len/beat)):
        p=st+b*beat; g=inten(p)
        if g>0.68 and b%2==0:
            m=int(0.8*SR); tq=np.arange(m)/SR
            f=55*np.exp(-tq*8)+42
            s=np.sin(2*np.pi*np.cumsum(f)/SR)*np.exp(-tq*5)*0.22*(g-0.6)*2.5
            add(L,p,s); add(R,p,s)
    # bass
    f=n2f(ch[0]-12); m=int(chord_len*SR); tq=np.arange(m)/SR
    s=np.sin(2*np.pi*f*tq)*env(m,0.3,1.0)*0.05
    add(L,st,s*inten(st)); add(R,st,s*inten(st))
    st+=chord_len; k+=1
# simple reverb: feedback combs
def rev(x):
    out=np.zeros_like(x)
    for d,g in ((0.0297,0.78),(0.0371,0.76),(0.0411,0.74),(0.0437,0.72)):
        D=int(d*SR*3); y=x.copy()
        for i in range(D,len(y),D):  # block-wise feedback
            y[i:i+D]+=g*y[i-D:i][:len(y[i:i+D])]
        out+=y
    return out/4
L=0.6*L+0.4*rev(L); R=0.6*R+0.4*rev(np.roll(R,240))
fade=np.ones(N); f=int(5*SR); fade[-f:]=np.linspace(1,0,f)**1.5; fi=int(2*SR); fade[:fi]=np.linspace(0,1,fi)
L*=fade;R*=fade; m=max(abs(L).max(),abs(R).max()); L/=m/0.8; R/=m/0.8
d=(np.stack([L,R],1)*32767).astype('<i2')
w=wave.open('music.wav','wb');w.setnchannels(2);w.setsampwidth(2);w.setframerate(SR);w.writeframes(d.tobytes());w.close()
print('done')
