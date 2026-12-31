import numpy as np,soundfile as sf,subprocess
sr=48000;rd=lambda f,o='':np.frombuffer(subprocess.run(f'ffmpeg -v error -i {f} {o} -f f32le -ac 2 -ar {sr} -'.split(),capture_output=True).stdout,np.float32).reshape(-1,2).copy()
Q=rd('mel/far.wav');I=rd('mel/i_far.wav');VF=rd('mel/v_far.wav');V=rd('mel/v_n7.wav');B=480/112/2;f0=17.59
def cut(x,a,b,fi=.01,fo=.02):
    y=x[int(a*sr):int(b*sr)].copy();n=int(fi*sr);y[:n]*=np.linspace(0,1,n)[:,None];n=int(fo*sr);y[-n:]*=np.linspace(1,0,n)[:,None];return y
def rub(y,semi,tempo):
    sf.write('mel/t.wav',y,sr);return rd('mel/t.wav',f'-af rubberband=pitch={2**(semi/12)}:tempo={tempo}:formant=preserved:pitchq=quality:channels=together')
p=rub(cut(V,57.65,59.25,.015,.06),-4.0,.95)*.85
w=cut(VF,64.0,64.17,.02,.03)*.8
bar=I[int((f0+8*B)*sr):int((f0+9*B)*sr)].copy();n=len(bar);out=np.concatenate([bar,np.zeros((int(.6*sr),2),np.float32)]);stem=np.zeros_like(out)
def put(y,t):a=int(t*sr);m=min(len(y),len(stem)-a);stem[a:a+m]+=y[:m]
put(p,.36);put(w,B+.32-.16)
# light room so the word sits with the choir
for d,g in((.043,.16),(.071,.12),(.113,.08),(.19,.05)):
    k=int(d*sr);stem[k:]+=stem[:-k].copy()*g
def join(k):
    t=Q[int((f0+k*B)*sr):].copy();x=np.concatenate([bar,t]);x[:len(stem)]+=stem;f=int(.012*sr);return x
sf.write('mel/hook8.wav',join(8),sr);sf.write('mel/hook30.wav',join(30),sr)
v=np.concatenate([np.zeros((n,2),np.float32),VF[int((f0+8*B)*sr):int((f0+11*B)*sr)]]);v[:len(stem)]+=stem;sf.write('mel/hv.wav',v,sr)
sf.write('mel/hp.wav',np.concatenate([join(8)[:int(6*B*sr)]]),sr)
