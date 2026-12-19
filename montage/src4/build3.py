import json, os, subprocess, sys
from concurrent.futures import ThreadPoolExecutor
from spec4 import CHAPS
SRC = json.load(open('src.json'))
os.makedirs('seg3', exist_ok=True)
os.makedirs('seg4', exist_ok=True)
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
        # portrait / squarish photo -> fill full 16:9 frame (crop around upper-middle)
        cy = s.get('cy', 0.35)
        return (f"scale=1920:-2:flags=lanczos,unsharp=5:5:0.4:5:5:0.0,crop=1920:1080:0:'(ih-1080)*{cy}',fps={FPS},"
                + push.replace('0.045', '0.06') + f",{GRADE}")
    if w >= h * 1.5:
        return f"{pre}{speed}fps={FPS},{enh}scale=1920:1080:force_original_aspect_ratio=increase:flags=lanczos,crop=1920:1080,{push},{GRADE}"
    # portrait / square video -> fill full 16:9 frame (no pillarbox)
    cy = s.get('cy', 0.35)
    return (f"{pre}{speed}fps={FPS},{enh}scale=1920:-2:flags=lanczos,unsharp=5:5:0.45:5:5:0.0,"
            f"crop=1920:1080:0:'(ih-1080)*{cy}',{push},{GRADE}")

def portrait(s):
    if s['id'] in ('tv1','tv2'): return False
    src = SRC[s['id']]; w, h = src['w'], src['h']
    if s['id'] == '3ddadd9b' and s['ss'] >= 30: return True
    return (w < h*1.3) if src['img'] else (w < h*1.5)

def segname(s):
    return f"{'seg4' if portrait(s) else 'seg3'}/{s['id']}_{s['ss']}_{s['d']}_{s.get('sp',1.0)}_{s.get('cy',0.35)}.mp4" if portrait(s) else f"seg3/{s['id']}_{s['ss']}_{s['d']}_{s.get('sp',1.0)}.mp4"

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
