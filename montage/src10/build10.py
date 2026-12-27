import json, os, subprocess, sys
from concurrent.futures import ThreadPoolExecutor
from spec10 import CHAPS
SRC = json.load(open('src9.json'))
os.makedirs('seg3', exist_ok=True)
os.makedirs('seg4', exist_ok=True)
os.makedirs('seg6', exist_ok=True)
os.makedirs('seg9', exist_ok=True)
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
    if s['id'] in ('tv1','tv2','P'): return False
    src = SRC[s['id']]; w, h = src['w'], src['h']
    if s['id'] == '3ddadd9b' and s['ss'] >= 30: return True
    return (w < h*1.3) if src['img'] else (w < h*1.5)

def segname(s):
    if s['id'] in ('P', 'C'):
        import hashlib
        if s['id'] == 'C':
            return 'seg9/C_' + hashlib.md5((json.dumps(s['pan']) + str(s['d']) + s.get('lay', '')).encode()).hexdigest()[:10] + '.mp4'
        return 'seg6/P_' + hashlib.md5((json.dumps(s['pan']) + str(s['d'])).encode()).hexdigest()[:10] + '.mp4'
    return f"{'seg4' if portrait(s) else 'seg3'}/{s['id']}_{s['ss']}_{s['d']}_{s.get('sp',1.0)}_{s.get('cy',0.35)}.mp4" if portrait(s) else f"seg3/{s['id']}_{s['ss']}_{s['d']}_{s.get('sp',1.0)}.mp4"

def render_panels(s, out):
    n = len(s['pan']); g = 8; W = (1920 - g * (n - 1)) // n; W -= W % 2
    tot = W * n + g * (n - 1); x0 = (1920 - tot) // 2
    d = s['d']; ins = []; fc = []
    for i, (id, ss) in enumerate(s['pan']):
        src = SRC[id]
        if src['img']:
            ins += ['-loop', '1', '-framerate', str(FPS), '-t', str(d + 0.2), '-i', src['f']]
        else:
            ins += ['-ss', str(ss), '-t', str(d + 0.2), '-i', src['f']]
        low = src['h'] < 1000 and src['w'] < 1900
        enh = "hqdn3d=1.2:1.2:4:4,unsharp=5:5:0.5:5:5:0.0," if low else ""
        z = 0.05 if src['img'] else 0.03
        fc.append(f"[{i}:v]fps={FPS},{enh}scale={W}:1080:force_original_aspect_ratio=increase:flags=lanczos,"
                  f"crop={W}:1080,scale=w='trunc({W}*(1+{z}*t/{d})/2)*2':h=-2:eval=frame:flags=lanczos,crop={W}:1080,"
                  f"tpad=stop_mode=clone:stop_duration={d},setpts=PTS-STARTPTS,{GRADE}[p{i}]")
    fc.append(f"color=c=0x0E1219:s=1920x1080:r={FPS}:d={d}[bg]")
    cur = '[bg]'
    for i in range(n):
        x = 1920 - x0 - (i + 1) * W - i * g   # RTL: first item on the right
        # staggered slide-up entrance
        t0 = 0.08 * i
        fc.append(f"{cur}[p{i}]overlay=x={x}:y='if(lt(t,{t0}+0.35),40*(1-(t-{t0})/0.35)*gte(t,{t0}),0)':enable='gte(t,{t0})':shortest=0[q{i}]")
        cur = f'[q{i}]'
    fc.append(f"{cur}format=yuv420p[out]")
    cmd = ['ffmpeg', '-v', 'error', '-y', *ins, '-filter_complex', ';'.join(fc), '-map', '[out]', '-t', str(d),
           '-an', '-r', str(FPS), '-pix_fmt', 'yuv420p', '-c:v', 'libx264', '-preset', 'veryfast', '-crf', '13', out]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode: print('ERR', s['key'], r.stderr[-1500:]); return None
    return out

LW = 1180; G = 8
def rects(lay, n):
    H = 1080
    if lay == 'c':
        w = (LW - G * (n - 1)) // n
        return [(LW - (i + 1) * w - i * G, 0, w, H) for i in range(n)]  # RTL: first item rightmost (next to card)
    if lay == 'r':
        h = (H - G * (n - 1)) // n
        return [(0, i * (h + G), LW, h) for i in range(n)]
    hw = (LW - G) // 2; hh = (H - G) // 2
    if lay == 'g':
        return [(hw + G, 0, hw, hh), (0, 0, hw, hh), (hw + G, hh + G, hw, hh), (0, hh + G, hw, hh)][:n]
    if lay == 't':
        return [(0, 0, LW, hh), (hw + G, hh + G, hw, hh), (0, hh + G, hw, hh)]
    if lay == 'l':  # big cell right (next to card) + two stacked on left
        bw = 700; sw = LW - bw - G
        return [(sw + G, 0, bw, H), (0, 0, sw, hh), (0, hh + G, sw, hh)]
    if lay == 'L':  # big wide top-right style: big on right half full height + 2 stacked
        bw = (LW - G) // 2
        return [(bw + G, 0, bw, H), (0, 0, bw, hh), (0, hh + G, bw, hh)]
    raise ValueError(lay)

def render_card(s, out):
    items = s['pan']; n = len(items); d = s['d']
    R = rects(s.get('lay', 'c'), n)
    ins = []; fc = []
    def src_in(id, ss, sp=1.0):
        src = SRC[id]
        if src['img']: return ['-loop', '1', '-framerate', str(FPS), '-t', str(d + 0.3), '-i', src['f']]
        return ['-ss', str(ss), '-t', str(d * sp + 0.3), '-i', src['f']]
    for i, it in enumerate(items):
        id, ss = it[0], it[1]; o = it[2] if len(it) > 2 else {}
        src = SRC[id]; x, y, w, h = R[i]
        ins += src_in(id, ss, o.get('sp', 1.0))
        low = src['h'] < 1000 and src['w'] < 1900 and not src['img']
        enh = "hqdn3d=1.2:1.2:4:4,unsharp=5:5:0.5:5:5:0.0," if low else ""
        spd = f"setpts={1/o['sp']:.4f}*PTS," if o.get('sp') else ""
        ar_src = src['w'] / src['h']; ar_cell = w / h
        mode = o.get('m') or ('fit' if (src['img'] and (ar_src / ar_cell > 1.45 or ar_cell / ar_src > 1.9)) else 'fill')
        z = 0.05 if src['img'] else 0.03
        push = f"scale=w='trunc({w}*(1+{z}*t/{d})/2)*2':h=-2:eval=frame:flags=lanczos,crop={w}:{h}"
        if mode == 'fill':
            cx = o.get('cx', 0.5); cy = o.get('cy', 0.4)
            fc.append(f"[{i}:v]{spd}fps={FPS},{enh}scale={w}:{h}:force_original_aspect_ratio=increase:flags=lanczos,"
                      f"crop={w}:{h}:'(iw-{w})*{cx}':'(ih-{h})*{cy}',{push},tpad=stop_mode=clone:stop_duration={d},setpts=PTS-STARTPTS,{GRADE}[p{i}]")
        else:
            fc.append(f"[{i}:v]{spd}fps={FPS},{enh}split[a{i}][b{i}];[a{i}]scale={w}:{h}:force_original_aspect_ratio=increase,crop={w}:{h},boxblur=28:3,eq=brightness=-0.18:saturation=0.8[bg{i}];"
                      f"[b{i}]scale={w-36}:{h-36}:force_original_aspect_ratio=decrease:flags=lanczos,unsharp=5:5:0.4:5:5:0.0[fg{i}];"
                      f"[bg{i}][fg{i}]overlay=(W-w)/2:(H-h)/2,tpad=stop_mode=clone:stop_duration={d},setpts=PTS-STARTPTS,{GRADE}[p{i}]")
    # card column background: blurred first item
    k = n; id0, ss0 = items[0][0], items[0][1]
    ins += src_in(id0, ss0)
    fc.append(f"[{k}:v]fps={FPS},scale=732:1080:force_original_aspect_ratio=increase,crop=732:1080,boxblur=40:4,eq=brightness=-0.32:saturation=0.7,tpad=stop_mode=clone:stop_duration={d},setpts=PTS-STARTPTS[cbg]")
    fc.append(f"color=c=0x0B0F16:s=1920x1080:r={FPS}:d={d}[bg]")
    fc.append(f"[bg][cbg]overlay=x=1188:y=0:shortest=0[b0]")
    cur = '[b0]'
    for i in range(n):
        x, y, w, h = R[i]; t0 = 0.07 * i
        fc.append(f"{cur}[p{i}]overlay=x={x}:y='{y}+if(lt(t,{t0}+0.35),36*(1-(t-{t0})/0.35)*gte(t,{t0}),0)':enable='gte(t,{t0})':shortest=0[q{i}]")
        cur = f'[q{i}]'
    fc.append(f"{cur}format=yuv420p[out]")
    cmd = ['ffmpeg', '-v', 'error', '-y', *ins, '-filter_complex', ';'.join(fc), '-map', '[out]', '-t', str(d),
           '-an', '-r', str(FPS), '-pix_fmt', 'yuv420p', '-c:v', 'libx264', '-preset', 'veryfast', '-crf', '14', out]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode: print('ERR', s['key'], r.stderr[-1500:]); return None
    return out

def render(s):
    out = segname(s)
    if os.path.exists(out): return out
    if s['id'] == 'P': return render_panels(s, out)
    if s['id'] == 'C': return render_card(s, out)
    if s['id'] == 'game':
        pass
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
