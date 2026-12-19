import os,json,subprocess
U='/root/.claude/uploads/460e1a90-1eeb-5447-b779-a1b6b2db33f1/'
out={}
for f in sorted(os.listdir(U)):
    p=U+f; i=f.split('-')[0]
    r=json.loads(subprocess.run(['ffprobe','-v','error','-show_streams','-show_format','-of','json',p],capture_output=True,text=True).stdout or '{}')
    v=[s for s in r.get('streams',[]) if s['codec_type']=='video']
    a=[s for s in r.get('streams',[]) if s['codec_type']=='audio']
    if not v: continue
    s=v[0]; rot=0
    for sd in s.get('side_data_list',[]):
        if 'rotation' in sd: rot=int(sd['rotation'])
    w,h=s['width'],s['height']
    if abs(rot)==90: w,h=h,w
    d=float(r['format'].get('duration',0) or 0)
    out[i]=dict(f=p,w=w,h=h,d=d,fps=s.get('avg_frame_rate'),aud=bool(a),img=f.lower().endswith(('jpg','jpeg','png','heic')))
json.dump(out,open('src.json','w'),indent=0)
for k,v in out.items(): print(k,v['w'],v['h'],round(v['d'],1),v['fps'],v['aud'],os.path.basename(v['f'])[9:40])
