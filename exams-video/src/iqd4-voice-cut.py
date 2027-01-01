import librosa,numpy as np,soundfile as sf,json
# line: file, approx start, approx end (from word timings), start of second phrase
P=dict(q1=('t2',.32,1.6),q2=('t1',1.761,3.32),n=('t1',3.681,5.48),
t1=('a2',0,2.8,1.84),t2=('a1',3.1,6.4,5.28),t3=('a2',6.8,10.72,9.36),t4=('a2',11.12,13.84,12.92),t5=('a2',14.24,17.52,16.12),
a1=('t2',22.16,25.0),a2=('t1',24.881,30.16,27.841),x=('t2',30.8,35.04,33.04),r=('t2',35.36,37.72),
m1=('t1',37.681,42.72,39.681),m2=('t1',43.121,48.72,44.881),e1=('t1',48.801,53.48,52.161),g=('t1',53.681,57.4,55.681),f=('t2',58.16,59.28))
C={};O={}
for k,(f,a,b,*s) in P.items():
    if f not in C:C[f]=sf.read(f'el/{f}.wav')
    y,sr=C[f];e=librosa.feature.rms(y=y,frame_length=480,hop_length=240)[0]
    def q(t,l,r):
        i,j=max(0,int((t-l)*200)),min(len(e),int((t+r)*200));return (i+int(np.argmin(e[i:j])))*240 if j>i else 0
    i=0 if a==0 else q(a,.3,.06);j=min(len(y),q(b,.02,.32)) if b<len(y)/sr-.15 else len(y)
    z=y[i:j];v=librosa.effects.split(z,top_db=46,frame_length=480,hop_length=120)
    p,o=max(0,v[0][0]-int(.03*sr)),min(len(z),v[-1][1]+int(.1*sr));z=z[p:o].copy()
    m=int(.008*sr);z[:m]*=np.linspace(0,1,m);m=int(.05*sr);z[-m:]*=np.linspace(1,0,m)
    sf.write(f'tts/z_{k}.wav',z,sr)
    f0=librosa.yin(librosa.resample(z,orig_sr=sr,target_sr=16000),fmin=120,fmax=450,sr=16000);rr=librosa.feature.rms(y=librosa.resample(z,orig_sr=sr,target_sr=16000),frame_length=2048,hop_length=512)[0];n=min(len(f0),len(rr));f0=f0[:n][rr[:n]>rr.max()*.25]
    O[k]=[round(len(z)/sr,2),round(s[0]-(i+p)/sr,2) if s else 0];print(k,f,O[k],'f0',round(float(np.median(f0))),'edge',round(float(e[min(len(e)-1,i//240)]),4),round(float(e[min(len(e)-1,j//240)]),4))
json.dump(O,open('el/pick.json','w'))
