exec(open('mel/umm.py').read().split("h=.03;")[0])
h=.03;m=int(2*h*sr);P=lambda t:int(t*sr);k=lambda j:f0+j*B
xe=lambda a,b,m:np.concatenate([a[:-m],a[-m:]*np.sqrt(1-np.linspace(0,1,m))[:,None]+b[:m]*np.sqrt(np.linspace(0,1,m))[:,None],b[m:]])
y=xe(x[P(k(-4)):P(k(13)+h)],I[P(k(8)-h):P(k(12)+h)],m);y=xe(y,I[P(k(35)-h):],m)
f=int(.25*sr);y[:f]*=np.linspace(0,1,f)[:,None]
# soft paper sounds: a light swish whenever the camera climbs, a drop for each raindrop
rng=np.random.default_rng(3);N=len(y);T=np.arange(N)/sr
import scipy.signal as ss
def add(s,t,g,p=0):
    a=int(t*sr);n=min(len(s),N-a);y[a:a+n]+=(s[:n,None]*g*np.array([1-max(p,0),1+min(p,0)])).astype(np.float32)
def swish(d,c=1400):
    n=int(d*sr);z=ss.sosfilt(ss.butter(2,[c*.5,c*1.8],'band',fs=sr,output='sos'),rng.standard_normal(n));return z/np.abs(z).max()*np.sin(np.linspace(0,np.pi,n))**2
def drop(f):
    n=int(.16*sr);u=np.arange(n)/sr;return np.sin(2*np.pi*(f*u+f*1.6*u*u))*np.exp(-u*30)
TS=[5.1,11.6,20.6,27.6,35.6]
for t in TS:add(swish(1.2),t-.05,.09)
for i in range(9):add(drop(620+70*(i%3)),11.6+2.95+i*.27,.06,(-1)**i*.4)
sf.write('mel/baad.wav',y,sr);print(N/sr)
