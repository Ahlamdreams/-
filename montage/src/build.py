import json,subprocess,glob,os
U='/root/.claude/uploads/460e1a90-1eeb-5447-b779-a1b6b2db33f1'
S=json.load(open('spec2.json'))['segments']
os.makedirs('seg',exist_ok=True)
def src(id): return glob.glob(f'{U}/{id}-*.mov')[0]
def run(c):
    r=subprocess.run(c,capture_output=True,text=True)
    if r.returncode: print(r.stderr[-2500:]); raise SystemExit(1)
durs=[]
for i,s in enumerate(S):
    out=f'seg/{i:02d}.mp4'
    slow=s.get('slow',1)
    if 'photo' in s:
        D=s['dur']; n=int(D*60)
        inputs=['-loop','1','-framerate','60','-t',str(D),'-i',f"{U}/{s['photo']}"]
        v=(f"[0:v]split[a][b];[a]scale=1920:1080:force_original_aspect_ratio=increase,crop=1920:1080,gblur=sigma=40,eq=brightness=-0.10:saturation=0.85[bg];"
           f"[b]scale=1440:2560:flags=lanczos,zoompan=z='1+0.06*on/{n}':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)':d=1:s=608x1080:fps=60[fg];"
           f"[bg][fg]overlay=(W-w)/2:0,setsar=1[v0]")
        ain=None
    else:
        D=(s['to']-s['ss'])*slow
        inputs=['-ss',str(s['ss']),'-t',str(s['to']-s['ss']),'-i',src(s['src'])]
        base=f"[0:v]setpts=(PTS-STARTPTS)*{slow}"
        if s.get('portrait'):
            v=(f"{base},split[a][b];[a]scale=1920:1080:force_original_aspect_ratio=increase,crop=1920:1080,gblur=sigma=40,eq=brightness=-0.10:saturation=0.85[bg];"
               f"[b]scale=-2:1080:flags=lanczos[fg];[bg][fg]overlay=(W-w)/2:0,fps=60,setsar=1[v0]")
        else:
            v=f"{base},scale=1920:1080:force_original_aspect_ratio=increase:flags=lanczos,crop=1920:1080,unsharp=5:5:0.35,fps=60,setsar=1[v0]"
        ain=s.get('vol',0)>0
    ovs=s.get('ov',[]); k=len(inputs)//2 if False else None
    fil=v; last='v0'; idx=1
    for j,o in enumerate(ovs):
        inputs+=['-loop','1','-framerate','60','-t',str(D),'-i',f"ov/{s['id']}_{j}.png"]
        t0=o['t0']; t1=min(o['t1'],D)
        fo='' if t1>=D else f",fade=out:st={t1-0.45}:d=0.45:alpha=1"
        fil+=f";[{idx}:v]format=rgba,fade=in:st={t0}:d=0.6:alpha=1{fo}[o{j}];[{last}][o{j}]overlay=0:'if(lt(t,{t0}+0.8),24*(1-(t-{t0})/0.8)*gte(t,{t0}),0)':eval=frame[w{j}]"
        last=f'w{j}'; idx+=1
    fil+=f";[{last}]format=yuv420p[vout]"
    if ain:
        at=f"atempo={1/slow}," if slow!=1 else ''
        fil+=f";[0:a]asetpts=PTS-STARTPTS,{at}volume={s['vol']},aresample=48000,aformat=channel_layouts=stereo,apad,atrim=0:{D}[aout]"
    else:
        inputs+=['-f','lavfi','-t',str(D),'-i','anullsrc=r=48000:cl=stereo']
        fil+=f";[{idx}:a]anull[aout]"
    run(['ffmpeg','-v','error','-y',*inputs,'-filter_complex',fil,'-map','[vout]','-map','[aout]','-t',str(D),
         '-c:v','libx264','-preset','medium','-crf','14','-r','60','-c:a','pcm_s16le',out.replace('.mp4','.mov')])
    durs.append(D); print(i,s['id'],round(D,2),flush=True)
json.dump(durs,open('durs.json','w'))
