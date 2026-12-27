"""Turn a static evidence collage (dark bg + white-framed cards + labels) into a motion clip.
Layers are cut from the image itself (no generation): bg (cards inpainted away), title, cards."""
import sys, subprocess, math
import cv2, numpy as np
from PIL import Image

FPS = 30

def layers(path):
    im = cv2.imread(path)
    H, W = im.shape[:2]
    m = (im.min(2) > 225).astype(np.uint8) * 255
    m = cv2.morphologyEx(m, cv2.MORPH_CLOSE, np.ones((9, 9), np.uint8))
    n, lab, st, _ = cv2.connectedComponentsWithStats(m)
    boxes = sorted([tuple(int(v) for v in st[i][:4]) for i in range(1, n)
                    if st[i][2] > 180 and st[i][3] > 150 and st[i][1] > 250], key=lambda b: -b[0])  # RTL order
    hole = np.zeros((H, W), np.uint8)
    regs = []
    for x, y, w, h in boxes:
        r = (max(0, x - 70), max(0, y - 25), min(W, x + w + 70), min(H, y + h + 135))
        regs.append(r); hole[r[1]:r[3], r[0]:r[2]] = 255
    tr = (0, 0, W, 255)
    hole[0:255, :] = 255
    small = cv2.resize(im, (W // 4, H // 4)); hs = cv2.resize(hole, (W // 4, H // 4))
    bg = cv2.inpaint(small, hs, 9, cv2.INPAINT_TELEA)
    bg = cv2.GaussianBlur(cv2.resize(bg, (W, H), interpolation=cv2.INTER_CUBIC), (0, 0), 18)
    diff = np.abs(im.astype(int) - bg.astype(int)).max(2)
    alpha = np.clip((diff - 14) * 9, 0, 255).astype(np.uint8)
    alpha = cv2.GaussianBlur(cv2.dilate(alpha, np.ones((5, 5), np.uint8)), (0, 0), 1.2)
    rgb = cv2.cvtColor(im, cv2.COLOR_BGR2RGB); bgr = cv2.cvtColor(bg, cv2.COLOR_BGR2RGB)
    def cut(r):
        x0, y0, x1, y1 = r
        a = alpha[y0:y1, x0:x1]
        return Image.fromarray(np.dstack([rgb[y0:y1, x0:x1], a]), 'RGBA'), (x0, y0)
    return Image.fromarray(bgr), cut(tr), [cut(r) for r in regs], (W, H)

def ease_out(x): x = min(max(x, 0), 1); return 1 - (1 - x) ** 3
def back(x):
    x = min(max(x, 0), 1); c = 1.5; return 1 + (c + 1) * (x - 1) ** 3 + c * (x - 1) ** 2

def render(path, out, d=11.0):
    bg, (title, tpos), cards, (W, H) = layers(path)
    bgbig = bg.resize((int(W * 1.12), int(H * 1.12)), Image.LANCZOS)
    p = subprocess.Popen(['ffmpeg', '-v', 'error', '-y', '-f', 'rawvideo', '-pix_fmt', 'rgb24', '-s', f'{W}x{H}', '-r', str(FPS),
                          '-i', '-', '-c:v', 'libx264', '-preset', 'veryfast', '-crf', '14', '-pix_fmt', 'yuv420p', out], stdin=subprocess.PIPE)
    N = int(d * FPS)
    for f in range(N):
        t = f / FPS
        # background drifts slowly (parallax depth)
        ox = int((bgbig.width - W) * (0.3 + 0.4 * t / d)); oy = int((bgbig.height - H) * 0.5)
        fr = bgbig.crop((ox, oy, ox + W, oy + H)).convert('RGBA')
        a = ease_out((t - 0.1) / 0.6)
        if a > 0:
            tl = title.copy(); tl.putalpha(tl.split()[3].point(lambda v: int(v * a)))
            fr.alpha_composite(tl, (tpos[0], tpos[1] - int(30 * (1 - a))))
        for i, (c, (x, y)) in enumerate(cards):
            t0 = 0.45 + 0.32 * i
            k = (t - t0) / 0.7
            if k <= 0: continue
            e = back(k); al = ease_out(k * 1.6)
            sc = 0.82 + 0.18 * e
            rot = (4 if i % 2 else -4) * (1 - ease_out(k))
            fl = 5 * math.sin(2 * math.pi * (t / 4.5) + i * 1.7) * ease_out(k - 0.6)
            cc = c.resize((max(1, int(c.width * sc)), max(1, int(c.height * sc))), Image.BICUBIC)
            if abs(rot) > 0.05: cc = cc.rotate(rot, Image.BICUBIC, expand=True)
            if al < 1: cc.putalpha(cc.split()[3].point(lambda v: int(v * al)))
            cx = x + c.width / 2; cy = y + c.height / 2 + 110 * (1 - e) + fl
            fr.alpha_composite(cc, (int(cx - cc.width / 2), int(cy - cc.height / 2)))
        # slow camera push over everything
        z = 1 + 0.05 * ease_out(t / d)
        if z > 1.001:
            cw, ch = W / z, H / z
            fr = fr.crop((int((W - cw) / 2), int((H - ch) / 2), int((W + cw) / 2), int((H + ch) / 2))).resize((W, H), Image.BILINEAR)
        p.stdin.write(fr.convert('RGB').tobytes())
    p.stdin.close(); p.wait()

if __name__ == '__main__':
    render(sys.argv[1], sys.argv[2], float(sys.argv[3]) if len(sys.argv) > 3 else 11.0)
