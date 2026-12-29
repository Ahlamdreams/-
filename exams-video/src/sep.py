# MDX-Net instrumental extraction (44.1 kHz, n_fft 6144, hop 1024)
import subprocess,sys,numpy as np,onnxruntime as ort
src,out=sys.argv[1:3];N=6144;hop=1024;F=3072;T=256
x=np.frombuffer(subprocess.run(f"ffmpeg -v error -i {src} -f f32le -ac 2 -ar 44100 -".split(),capture_output=True).stdout,np.float32).reshape(-1,2).T
chunk=hop*(T-1);trim=N//2;gen=chunk-2*trim;w=np.hanning(N+1)[:N].astype(np.float32)
S=ort.InferenceSession('mdx/UVR-MDX-NET-Inst_HQ_3.onnx');n=x.shape[1];pad=gen-n%gen
m=np.concatenate([np.zeros((2,trim),np.float32),x,np.zeros((2,pad+trim),np.float32)],1);res=[]
def stft(a):
    a=np.pad(a,((0,0),(N//2,N//2)),'reflect');return np.stack([np.fft.rfft(a[:,i*hop:i*hop+N]*w,axis=1) for i in range(T)],-1)
def istft(z):
    L=chunk+N;y=np.zeros((2,L));e=np.zeros(L)
    for i in range(T):
        y[:,i*hop:i*hop+N]+=np.fft.irfft(z[:,:,i],N,axis=1)*w;e[i*hop:i*hop+N]+=w*w
    return (y/np.maximum(e,1e-8))[:,N//2:-N//2]
for s in range(0,n+pad,gen):
    z=stft(m[:,s:s+chunk]);q=np.stack([z[0,:F].real,z[0,:F].imag,z[1,:F].real,z[1,:F].imag])[None].astype(np.float32);q[:,:,:3]=0
    o=S.run(None,{'input':q})[0][0];Z=np.zeros((2,N//2+1,T),complex);Z[0,:F]=o[0]+1j*o[1];Z[1,:F]=o[2]+1j*o[3];res.append(istft(Z)[:,trim:-trim])
y=(np.concatenate(res,1)[:,:n]*1.022).T.astype(np.float32)
subprocess.run(f"ffmpeg -v error -y -f f32le -ar 44100 -ac 2 -i - -ar 48000 {out}".split(),input=y.tobytes())
v=x.T-y;r=lambda a:[round(float(20*np.log10(np.sqrt((a[i*44100:(i+2)*44100]**2).mean())+1e-6))) for i in range(0,n//44100-1,2)]
print('inst',r(y));print('voc ',r(v))
