import json,subprocess,numpy as np,wave
def dur(f): return float(subprocess.run(['ffprobe','-v','error','-show_entries','format=duration','-of','csv=p=0',f],capture_output=True,text=True).stdout)
# (file, transition-into, T, audio volume expr)
P='seg/'
plan=[('A',None,0),('B','fade',0.6),('C','fadewhite',0.25),
 ('01','fadewhite',0.25),('02','fade',0.35),('03','fade',0.35),
 ('04','smoothleft',0.4),('05','fade',0.35),('08','fade',0.4),('09','fade',0.3),('10','fade',0.35),('07','fade',0.4),('tv1','fade',0.4),('12','fade',0.35),('13','fade',0.3),
 ('14','smoothleft',0.4),('tv2','fade',0.4),('16','fade',0.35),('17','fade',0.35),
 ('18','smoothleft',0.4),('19','fade',0.3),('20','fade',0.35),('21','fade',0.4),('22','fadeblack',0.8)]
files=[P+f+'.mov' for f,_,_ in plan]; D=[dur(f) for f in files]
starts=[0.0]; cum=D[0]
for i in range(1,len(plan)):
    T=plan[i][2]; s=cum-T; starts.append(s); cum=s+D[i]
total=cum; print('total',round(total,2))
st={plan[i][0]:starts[i] for i in range(len(plan))}
# narration parts (start,end in narr.wav) -> timeline position
narr=[(0.0,10.5,st['B']+0.8),(10.6,21.42,st['01']+0.3),(21.42,33.15,st['10']+0.3),(33.15,50.8,st['14']+0.4),(50.8,61.2,max(st['18']+0.4,st['14']+0.4+17.65+0.35)),(61.25,66.85,st['22']+1.2)]
for a,b,t in narr: print('narr',a,b,'at',round(t,2),'ends',round(t+b-a,2))
# sfx
SR=48000
def wav(name,x):
    x=np.clip(x,-1,1); d=(np.stack([x,x],1)*32767).astype('<i2')
    w=wave.open(name,'wb');w.setnchannels(2);w.setsampwidth(2);w.setframerate(SR);w.writeframes(d.tobytes());w.close()
rng=np.random.default_rng(1)
n=int(0.7*SR);t=np.arange(n)/SR;noise=rng.standard_normal(n)
# whoosh: noise through moving resonant-ish smoothing
env=np.sin(np.pi*np.clip(t/0.7,0,1))**2
k=np.linspace(0.02,0.25,n); y=np.zeros(n); acc=0
for i in range(n): acc+=k[i]*(noise[i]-acc); y[i]=acc
wav('whoosh.wav',y*env*1.2)
n=int(1.6*SR);t=np.arange(n)/SR; f=60*np.exp(-t*4)+38
hit=np.sin(2*np.pi*np.cumsum(f)/SR)*np.exp(-t*2.5)*0.9+rng.standard_normal(n)*np.exp(-t*30)*0.15
wav('hit.wav',hit)
sfx=[('hit.wav',st['C']),('whoosh.wav',st['04']-0.35),('whoosh.wav',st['14']-0.35),('whoosh.wav',st['18']-0.35),('hit.wav',st['B']+8.9)]
sfx+=[('whoosh.wav',st['C']+0.42*i-0.2) for i in (3,6,9)]
subprocess.run(['python3','music.py',str(total)],check=True)
json.dump(dict(total=total,starts=st,narr=narr,sfx=sfx),open('timeline.json','w'),indent=1)
# build ffmpeg
inp=[];fc=[]
for f in files: inp+=['-i',f]
k=len(files)
v='[0:v]'; a='[0:a]'; 
for i in range(1,k):
    T=plan[i][2]; off=starts[i]
    fc.append(f"{v}[{i}:v]xfade=transition={plan[i][1]}:duration={T}:offset={off:.4f}[v{i}]"); v=f'[v{i}]'
    ai=f'[{i}:a]'
    if plan[i][0]=='20': fc.append(f"[{i}:a]volume='if(lt(t,4.2),0.18,1)':eval=frame[ad{i}]"); ai=f'[ad{i}]'
    elif plan[i][0] not in ('A',): fc.append(f"[{i}:a]volume=0.55[ad{i}]"); ai=f'[ad{i}]'
    fc.append(f"{a}{ai}acrossfade=d={T}[a{i}]"); a=f'[a{i}]'
fc.append(f"{v}fade=out:st={total-1.2}:d=1.2,format=yuv420p[vout]")
inp+=['-i','narr.wav']; ni=k
parts=[]
for j,(s0,s1,t) in enumerate(narr):
    fc.append(f"[{ni}:a]atrim={s0}:{s1},asetpts=PTS-STARTPTS,volume=1.15,adelay={int(t*1000)}|{int(t*1000)}[n{j}]"); parts.append(f'[n{j}]')
for j,(f,t) in enumerate(sfx):
    inp+=['-i',f]; fc.append(f"[{k+1+j}:a]volume=0.55,adelay={int(t*1000)}|{int(t*1000)}[x{j}]"); parts.append(f'[x{j}]')
inp+=['-i','music.wav']; mi=k+1+len(sfx)
fc.append(f"{''.join(parts[:len(narr)])}amix=inputs={len(narr)}:normalize=0,apad[narrall]")
fc.append("[narrall]asplit[nv][nsc]")
fc.append(f"{a}asplit[clip][csc]")
fc.append("[nsc][csc]amix=inputs=2:normalize=0[sc]")
fc.append(f"[{mi}:a]volume=0.55[mus];[mus][sc]sidechaincompress=threshold=0.03:ratio=6:attack=20:release=600[mduck]")
fc.append(f"[clip][nv][mduck]{''.join(parts[len(narr):])}amix=inputs={3+len(sfx)}:normalize=0,atrim=0:{total},afade=t=out:st={total-2}:d=2,alimiter=limit=0.95[aout]")
cmd=['ffmpeg','-v','error','-y',*inp,'-filter_complex',';'.join(fc),'-map','[vout]','-map','[aout]',
     '-c:v','libx264','-preset','slow','-crf','16','-profile:v','high','-pix_fmt','yuv420p','-r','60','-movflags','+faststart',
     '-c:a','aac','-b:a','256k','-ar','48000','final.mp4']
r=subprocess.run(cmd,capture_output=True,text=True); print(r.returncode,r.stderr[-3000:])
