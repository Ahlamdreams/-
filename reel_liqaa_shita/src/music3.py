import numpy as np,subprocess
SR=44100;DUR=43.0;N=int(SR*DUR);t=np.arange(N)/SR
out=np.zeros((N,2))
def note(f):return 440*2**((f-69)/12)
BPM=68;beat=60/BPM;bar=4*beat
# progression (Am F C G) with voicings
prog=[[50,57,62,66],[47,54,59,62],[43,50,55,59],[45,52,57,61]]
rng=np.random.default_rng(11)
def pad(freqs,t0,t1,amp):
    a=int(t0*SR);b=min(N,int(t1*SR));n=b-a;tt=np.arange(n)/SR;env=np.minimum(1,tt/1.2)*np.minimum(1,(n/SR-tt)/1.0)
    for f in freqs:
        for d,pan in((-0.12,.3),(0.12,.7)):
            ff=note(f+d/1)*1
            w=np.sin(2*np.pi*ff*tt)+.35*np.sin(2*np.pi*2*ff*tt)+.12*np.sin(2*np.pi*3*ff*tt)
            w*=env*amp*(1+.15*np.sin(2*np.pi*.3*tt+f))
            out[a:b,0]+=w*(1-pan);out[a:b,1]+=w*pan
def pluck(f,t0,amp,pan=.5,dec=1.6):
    a=int(t0*SR);n=min(int(3.5*SR),N-a)
    if n<=0:return
    tt=np.arange(n)/SR;ff=note(f);env=np.exp(-tt*dec)*np.minimum(1,tt/.005)
    w=(np.sin(2*np.pi*ff*tt)+.4*np.sin(2*np.pi*2*ff*tt)*np.exp(-tt*3)+.15*np.sin(2*np.pi*3*ff*tt)*np.exp(-tt*5))*env*amp
    out[a:a+n,0]+=w*(1-pan);out[a:a+n,1]+=w*pan
def bell(f,t0,amp):
    a=int(t0*SR);n=min(int(4*SR),N-a);tt=np.arange(n)/SR;ff=note(f)
    w=(np.sin(2*np.pi*ff*tt)+.5*np.sin(2*np.pi*2.76*ff*tt)*np.exp(-tt*2)+.3*np.sin(2*np.pi*5.4*ff*tt)*np.exp(-tt*4))*np.exp(-tt*1.2)*amp
    out[a:a+n]+=w[:,None]*.5
nb=int(DUR/bar)+1
for i in range(nb):
    ch=prog[i%4];t0=i*bar
    pad(ch,t0,t0+bar+.6,.018 if i<2 else .026)
    pad([ch[0]-12],t0,t0+bar+.4,.03 if i>=2 else 0)
    if i>=1:
        arp=[ch[0]+12,ch[1]+12,ch[2]+12,ch[3]+12,ch[2]+12,ch[1]+12,ch[3]+12,ch[2]+24 if False else ch[2]+12]
        for j,f in enumerate(arp):pluck(f,t0+j*beat/2,.05 if i<3 else .07,pan=.3+.4*(j%2))
    if i>=4:
        mel=[ch[3]+12,None,ch[2]+12,ch[1]+12]
        for j,f in enumerate(mel):
            if f:pluck(f+12,t0+j*beat,.045,.5,1.0)
for tb in [0.3,5.0,10.0,17.0,24.0,31.0,36.2]:bell(86,tb,.045)
# winter wind
wn=rng.standard_normal(N);from numpy.fft import rfft,irfft
W=rfft(wn);fr=np.fft.rfftfreq(N,1/SR);W*=np.exp(-((fr-500)/350)**2);wind=irfft(W,N);wind/=np.abs(wind).max()
wind*=.05*(.6+.4*np.sin(2*np.pi*.11*t))
out[:,0]+=wind;out[:,1]+=np.roll(wind,800)
# simple reverb
for d,g in((0.031,.35),(0.047,.3),(0.071,.25),(0.113,.2),(0.167,.15)):
    k=int(d*SR);out[k:,0]+=out[:-k,1]*g*.5;out[k:,1]+=out[:-k,0]*g*.5
fi=int(1.5*SR);out[:fi]*=np.linspace(0,1,fi)[:,None];fo=int(3.5*SR);out[-fo:]*=np.linspace(1,0,fo)[:,None]
out/=np.abs(out).max()/0.85
subprocess.run(['ffmpeg','-y','-v','error','-f','f64le','-ar',str(SR),'-ac','2','-i','-','-c:a','pcm_s16le','jb/music3.wav'],input=out.astype(np.float64).tobytes())
