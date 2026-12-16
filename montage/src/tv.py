import subprocess,sys
from PIL import Image,ImageDraw
U='/root/.claude/uploads/460e1a90-1eeb-5447-b779-a1b6b2db33f1'
def mk(name,photo,y0,quad,clip,slow,cap,capt0):
    S=4; W,H=2880,1620
    q=[(x*S,(y-y0)*S) for x,y in quad]  # TL TR BR BL
    m=Image.new('L',(W,H),0); ImageDraw.Draw(m).polygon(q,fill=255); m.save(f'{name}_mask.png')
    xs=[p[0] for p in q]; ys=[p[1] for p in q]
    bw=(max(xs)-min(xs))*1.10; cx=(max(xs)+min(xs))/2; cy=(max(ys)+min(ys))/2
    z0=W/bw
    src=subprocess.run(f"ls {U}/{clip}-*.mov",shell=True,capture_output=True,text=True).stdout.split()[0]
    dur=float(subprocess.run(['ffprobe','-v','error','-show_entries','format=duration','-of','csv=p=0',src],capture_output=True,text=True).stdout)
    D=round(dur*slow,3); N=int(D*60)
    p=f"(1-cos(PI*min(max((on-60)/{N-100},0),1)))/2"
    z=f"pow({z0},1-{p})"
    x=f"max(0,min(iw-iw/zoom,((1-{p})*{cx}+{p}*iw/2)-iw/zoom/2))"
    y=f"max(0,min(ih-ih/zoom,((1-{p})*{cy}+{p}*ih/2)-ih/zoom/2))"
    (x0,y0_),(x1,y1),(x3,y3),(x2,y2)=q  # perspective order: TL,TR,BL,BR
    fil=(f"[0:v]crop=720:405:0:{y0},scale={W}:{H}:flags=lanczos,loop=-1:1,fps=60[bg];"
         f"[1:v]setpts=(PTS-STARTPTS)*{slow},fps=60,scale={W}:{H}:flags=lanczos,eq=brightness=-0.02:contrast=1.03,format=rgba,"
         f"perspective={x0}:{y0_}:{x1}:{y1}:{x2}:{y2}:{x3}:{y3}:sense=destination[cl];"
         f"[2:v]loop=-1:1,fps=60,format=gray[mk];[cl][mk]alphamerge[clm];"
         f"[bg][clm]overlay=0:0:shortest=1,trim=duration={D},"
         f"zoompan=z='{z}':x='{x}':y='{y}':d=1:s=1920x1080:fps=60,setsar=1[v0];"
         f"[3:v]format=rgba,fade=in:st={capt0}:d=0.6:alpha=1[o];[v0][o]overlay=0:0,format=yuv420p[vout];"
         f"[1:a]asetpts=PTS-STARTPTS,atempo={1/slow},volume=0.5,aresample=48000,aformat=channel_layouts=stereo,apad,atrim=0:{D}[aout]")
    cmd=['ffmpeg','-v','error','-y','-loop','1','-i',f'{U}/{photo}','-i',src,'-loop','1','-i',f'{name}_mask.png','-loop','1','-t',str(D),'-i',cap,
         '-filter_complex',fil,'-map','[vout]','-map','[aout]','-t',str(D),'-c:v','libx264','-crf','14','-preset','medium','-c:a','pcm_s16le',f'seg/{name}.mov']
    r=subprocess.run(cmd,capture_output=True,text=True); print(name,D,r.returncode,r.stderr[-1500:])
#mk('tv1','0c8bc2c1-image.jpg',110,[(22.7,212.3),(377.3,210.7),(380.7,416),(40.7,411.7)],'51151acf',1.4,'ov/c8_0.png',2.6)
mk('tv2','2cb9583b-image.jpg',26,[(329.3,101.7),(500.7,123.3),(476.7,336.7),(303.3,349.3)],'11c2967c',1.7,'ov/d2_0.png',2.6)
