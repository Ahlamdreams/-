"""Still photo -> motion clip. 'par': 2.5D parallax (subject cut out with rembg, background inpainted,
the two layers move at different depths). 'cam': handheld camera move for flat items (drawings, sheets).
Pixels are only moved/scaled - nothing is generated, faces are untouched."""
import sys, subprocess, math
import cv2, numpy as np
from PIL import Image

FPS = 30

def ease(x): x = min(max(x, 0), 1); return x * x * (3 - 2 * x)

def prep(path):
    im = Image.open(path).convert('RGB')
    w, h = im.size
    if w >= h: W = 1920; H = int(round(1920 * h / w / 2)) * 2
    else: H = 1920; W = int(round(1920 * w / h / 2)) * 2
    im = im.resize((W, H), Image.LANCZOS)
    if min(w, h) < 900:
        a = cv2.cvtColor(np.array(im), cv2.COLOR_RGB2BGR)
        a = cv2.fastNlMeansDenoisingColored(a, None, 3, 3, 7, 21)
        a = cv2.addWeighted(a, 1.5, cv2.GaussianBlur(a, (0, 0), 2), -0.5, 0)
        im = Image.fromarray(cv2.cvtColor(a, cv2.COLOR_BGR2RGB))
    return im

_sess = None
def cutout(im):
    global _sess
    from rembg import remove, new_session
    if _sess is None: _sess = new_session('isnet-general-use')
    small = im.copy(); small.thumbnail((1280, 1280))
    m = remove(small, session=_sess, only_mask=True).resize(im.size, Image.BILINEAR)
    return np.array(m)

def render(path, out, d=11.0, mode='par', dirn=1):
    im = prep(path); W, H = im.size
    rgb = np.array(im)
    if mode == 'par':
        m = cutout(im)
        cover = m.mean() / 255
        if cover < 0.04 or cover > 0.85: mode = 'cam'
    if mode == 'par':
        hole = cv2.dilate((m > 90).astype(np.uint8) * 255, np.ones((31, 31), np.uint8))
        sm = cv2.resize(cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR), (W // 3, H // 3)); hs = cv2.resize(hole, (W // 3, H // 3))
        bg = cv2.inpaint(sm, hs, 7, cv2.INPAINT_TELEA)
        bg = cv2.resize(bg, (W, H), interpolation=cv2.INTER_CUBIC)
        # keep real background texture outside the hole
        keep = (cv2.GaussianBlur(hole, (0, 0), 6) / 255.0)[..., None]
        bg = (cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR) * (1 - keep) + bg * keep).astype(np.uint8)
        bgI = Image.fromarray(cv2.cvtColor(bg, cv2.COLOR_BGR2RGB))
        mb = ((m > 100) * 255).astype(np.uint8)
        mb = cv2.morphologyEx(mb, cv2.MORPH_CLOSE, np.ones((7, 7), np.uint8))
        n_, lab_, st_, _ = cv2.connectedComponentsWithStats(mb)
        for j in range(1, n_):
            if st_[j][4] < 0.004 * W * H: mb[lab_ == j] = 0
        a = cv2.GaussianBlur(mb, (0, 0), 1.2)
        fgI = Image.fromarray(np.dstack([rgb, a]), 'RGBA')
    p = subprocess.Popen(['ffmpeg', '-v', 'error', '-y', '-f', 'rawvideo', '-pix_fmt', 'rgb24', '-s', f'{W}x{H}', '-r', str(FPS),
                          '-i', '-', '-c:v', 'libx264', '-preset', 'veryfast', '-crf', '14', '-pix_fmt', 'yuv420p', out], stdin=subprocess.PIPE)
    N = int(d * FPS)
    def view(img, z, dx, dy, rot=0.0, anchor_y=0.5):
        # crop a window of size W/z,H/z centered with offsets, then scale to W,H
        cw, ch = W / z, H / z
        cx = W / 2 + dx * W; cy = H * anchor_y + (H / 2 - H * anchor_y) / z + dy * H
        box = (cx - cw / 2, cy - ch / 2, cx + cw / 2, cy + ch / 2)
        if rot:
            img = img.rotate(rot, Image.BICUBIC, center=(cx, cy))
        return img.transform((W, H), Image.EXTENT, box, Image.BICUBIC)
    for f in range(N):
        t = f / FPS; e = ease(t / d)
        sh = 0.0012 * math.sin(2 * math.pi * t / 3.1) + 0.0008 * math.sin(2 * math.pi * t / 1.7 + 1)
        sv = 0.0010 * math.sin(2 * math.pi * t / 2.6 + 2)
        rot = 0.25 * math.sin(2 * math.pi * t / 4.3)
        if mode == 'par':
            fr = view(bgI, 1.06 + 0.03 * e, dirn * (-0.012 + 0.024 * e) + sh, sv, rot)
            fg = view(fgI, 1.07 + 0.075 * e, dirn * (0.010 - 0.020 * e) + sh * 1.3, sv * 1.3, rot, anchor_y=0.85)
            fr = fr.convert('RGBA'); fr.alpha_composite(fg); fr = fr.convert('RGB')
        else:
            fr = view(im, 1.04 + 0.10 * e, dirn * (-0.02 + 0.04 * e) + sh * 1.5, sv * 1.5 + 0.01 * (e - 0.5), rot * 1.4)
        p.stdin.write(fr.tobytes())
    p.stdin.close(); p.wait()
    return mode

if __name__ == '__main__':
    print(render(sys.argv[1], sys.argv[2], float(sys.argv[3]), sys.argv[4] if len(sys.argv) > 4 else 'par'))
