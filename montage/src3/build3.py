import json, os, subprocess, sys
from concurrent.futures import ThreadPoolExecutor
from spec3 import CHAPS
SRC = json.load(open('src.json'))
os.makedirs('seg3', exist_ok=True)
FPS = 30

def timing():
    t = 0; first = True
    for cn, sh in CHAPS:
        for i, s in enumerate(sh):
            xf = s.get('xf', ('fade', 0.12))
            s['xfd'] = 0 if first else xf[1]
            t -= s['xfd']; s['T'] = round(t, 4)
            t += s['d']; first = False
            s['key'] = f"{cn}_{i:02d}"
    return t

GRADE = "eq=contrast=1.04:saturation=1.07:gamma=0.99"

def vf_for(s):
    id = s['id']; d = s['d']; sp = s.get('sp', 1.0)
    push = f"scale=w='trunc(1920*(1+0.045*t/{d})/2)*2':h=-2:eval=frame:flags=lanczos,crop=1920:1080"
    if id in ('tv1', 'tv2'):
        return None
    src = SRC[id]
    w, h = src['w'], src['h']
    low = h < 1000 and w < 1900
    enh = "hqdn3d=1.2:1.2:4:4,unsharp=5:5:0.55:5:5:0.0," if low else ""
    pre = ""
    if id == '3ddadd9b' and s['ss'] >= 30:
        pre = "crop=576:576:224:0,"; w, h = 576, 576
    speed = f"setpts={1/sp:.5f}*PTS," if sp != 1 else ""
    if src['img']:
        # Ken Burns
        if w >= h * 1.3:
            return (f"scale=-2:1080:flags=lanczos,crop=1920:1080,"
                    if w / h >= 16 / 9 else "scale=1920:-2:flags=lanczos,crop=1920:1080,") + \
                   f"fps={FPS}," + push.replace('0.045', '0.08') + f",{GRADE}"
        # portrait / squarish photo -> blurred fill
        return (f"fps={FPS},split[a][b];[a]scale=1920:1080:force_original_aspect_ratio=increase,crop=1920:1080,boxblur=40:2,eq=brightness=-0.10:saturation=0.8[bg];"
                f"[b]scale=-2:1080:flags=lanczos,scale=w='trunc(iw*(1+0.06*t/{d})/2)*2':h=-2:eval=frame,crop=iw:1080[fg];[bg][fg]overlay=(W-w)/2:(H-h)/2,{GRADE}")
    if w >= h * 1.5:
        return f"{pre}{speed}fps={FPS},{enh}scale=1920:1080:force_original_aspect_ratio=increase:flags=lanczos,crop=1920:1080,{push},{GRADE}"
    # portrait / square video -> blurred bg + centered fg
    return (f"{pre}{speed}fps={FPS},{enh}split[a][b];[a]scale=1920:1080:force_original_aspect_ratio=increase,crop=1920:1080,boxblur=40:2,eq=brightness=-0.10:saturation=0.8[bg];"
            f"[b]scale=-2:1080:flags=lanczos,scale=w='trunc(iw*(1+0.05*t/{d})/2)*2':h=-2:eval=frame,crop=iw:1080[fg];[bg][fg]overlay=(W-w)/2:(H-h)/2,{GRADE}")

def segname(s):
    return f"seg3/{s['id']}_{s['ss']}_{s['d']}_{s.get('sp',1.0)}.mp4"

def render(s):
    out = segname(s)
    if os.path.exists(out): return out
    d = s['d']; sp = s.get('sp', 1.0)
    if s['id'] in ('tv1', 'tv2'):
        cmd = ['ffmpeg', '-v', 'error', '-y', '-i', f"seg/{s['id']}.mov", '-t', str(d), '-vf', f"fps={FPS},tpad=stop_mode=clone:stop_duration=1,{GRADE}"]
    else:
        src = SRC[s['id']]
        if src['img']:
            cmd = ['ffmpeg', '-v', 'error', '-y', '-loop', '1', '-framerate', str(FPS), '-t', str(d + 0.1), '-i', src['f']]
        else:
            cmd = ['ffmpeg', '-v', 'error', '-y', '-ss', str(s['ss']), '-t', str(d * sp + 0.2), '-i', src['f']]
        vf = vf_for(s)
        cmd += ['-filter_complex' if '[' in vf else '-vf', vf + ",tpad=stop_mode=clone:stop_duration=1" if '[' not in vf else vf + "[o0];[o0]tpad=stop_mode=clone:stop_duration=1"]
    cmd += ['-t', str(d), '-an', '-r', str(FPS), '-pix_fmt', 'yuv420p', '-c:v', 'libx264', '-preset', 'veryfast', '-crf', '13', out]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode: print('ERR', s['key'], r.stderr[-800:]); return None
    return out

if __name__ == '__main__':
    total = timing()
    print('total', round(total, 2))
    shots = [s for _, sh in CHAPS for s in sh]
    with ThreadPoolExecutor(3) as ex:
        for o in ex.map(render, shots): print(o, flush=True)
