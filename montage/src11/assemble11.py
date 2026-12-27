import json, subprocess, os, sys
import build11 as build3
from spec11 import CHAPS
TOTAL = build3.timing()
SRC = build3.SRC
os.makedirs('ch11', exist_ok=True); os.makedirs('aud3', exist_ok=True)
def run(cmd):
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode: print(r.stderr[-2000:]); sys.exit(1)

def dur(f):
    return float(subprocess.run(['ffprobe','-v','error','-show_entries','format=duration','-of','csv=p=0',f],capture_output=True,text=True).stdout)

# ---- 1. chapters via xfade
chapfiles = []
for cn, sh in CHAPS:
    out = f'ch11/{cn}.mp4'; chapfiles.append(out)
    if os.path.exists(out) and 'v' not in sys.argv: continue
    ins = []; fc = []; cur = '[0:v]'; L = sh[0]['d']
    for i, s in enumerate(sh):
        ins += ['-i', build3.segname(s)]
    for i, s in enumerate(sh[1:], 1):
        t, dd = s.get('xf', ('fade', 0.12))
        off = L - dd
        fc.append(f"{cur}[{i}:v]xfade=transition={t}:duration={dd}:offset={off:.4f}[x{i}]")
        cur = f'[x{i}]'; L = L + s['d'] - dd
    run(['ffmpeg','-v','error','-y',*ins,'-filter_complex',';'.join(fc) if fc else '[0:v]null[x0]','-map',cur if fc else '[x0]',
         '-c:v','libx264','-preset','veryfast','-crf','12','-pix_fmt','yuv420p','-r','30',out])
    print(cn, round(L,2), round(dur(out),2), flush=True)

# ---- 2. join chapters + overlays + fades
OV = json.load(open('ovlist11.json'))
ins = []; fc = []
for f in chapfiles: ins += ['-i', f]
cur = '[0:v]'; L = dur(chapfiles[0])
for i, (cn, sh) in enumerate(CHAPS[1:], 1):
    t, dd = sh[0]['xf']
    fc.append(f"{cur}[{i}:v]xfade=transition={t}:duration={dd}:offset={L-dd:.4f}[j{i}]"); cur = f'[j{i}]'
    L = L + dur(chapfiles[i]) - dd
print('video length', round(L, 2), 'spec', round(TOTAL, 2))
n0 = len(chapfiles)
for k, o in enumerate(OV):
    idx = n0 + k
    ins += ['-framerate', '30', '-i', f"ovf/{o['id']}/%04d.png"]
    nfr = len([x for x in os.listdir('ovf/'+o['id']) if x.endswith('.png')])
    hold = max(0.1, o['dur'] - nfr / 30)
    fc.append(f"[{idx}:v]format=rgba,tpad=stop_mode=clone:stop_duration={hold:.3f},fade=t=out:st={o['dur']-0.35:.3f}:d=0.35:alpha=1,setpts=PTS-STARTPTS+{o['T']:.4f}/TB[o{k}]")
    fc.append(f"{cur}[o{k}]overlay=eof_action=pass:format=auto[v{k}]"); cur = f'[v{k}]'
fc.append(f"{cur}fade=t=in:st=0:d=0.8,fade=t=out:st={L-1.5:.3f}:d=1.5,format=yuv420p[vout]")
open('fc_video.txt','w').write(';\n'.join(fc))
if 'nofinal' not in sys.argv:
    run(['ffmpeg','-v','error','-y',*ins,'-filter_complex_script','fc_video.txt','-map','[vout]','-t',f'{L:.3f}',
         '-c:v','libx264','-preset','medium','-crf','17','-r','30','-pix_fmt','yuv420p','-movflags','+faststart','video11.mp4'])
    print('video4 done', dur('video11.mp4'))
json.dump(L, open('vlen11.json','w'))
