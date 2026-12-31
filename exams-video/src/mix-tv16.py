import numpy as np,soundfile as sf
exec(open('mel/hook.py').read().split("def rub")[0])
S0=.45;x=Q.copy();n=min(len(x),len(I));w=np.zeros(n,np.float32)
def ramp(a,b,fi,fo):
    A,B_=int(a*sr),int(b*sr);p,q=int(fi*sr),int(fo*sr);w[A:B_]=1;w[A:A+p]=np.linspace(0,1,p);w[B_-q:B_]=np.linspace(1,0,q)
for a,b in((34.7,36.89),(45.68,47.63),(70.2,72.29),(82.0,84.05)):ramp(a,b,.06,.03)
x=x[:n]*(1-w[:,None])+I[:n]*w[:,None]
sf.write('mel/umm.wav',x,sr)
def xf(a,b,m):
    r=np.linspace(0,1,m)[:,None];return np.concatenate([a[:-m],a[-m:]*np.sqrt(1-r)+b[:m]*np.sqrt(r),b[m:]])
h=.03;m=int(2*h*sr);P=lambda t:int(t*sr);k=lambda j:f0+j*B
y=xf(x[P(S0):P(k(35)+h)],x[P(k(-4)-h):P(k(0)+h)],m);y=xf(y,x[P(k(35)-h):],m)
f=int(.25*sr);y[:f]*=np.linspace(0,1,f)[:,None];sf.write('mel/tvmix.wav',y,sr);print(len(y)/sr,k(35)-S0)
