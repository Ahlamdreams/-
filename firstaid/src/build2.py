#!/usr/bin/env python3
"""v2 (60 s): Omani reference stills with slow camera moves + training clips + new narration."""
import subprocess, os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
C, R, A, O, M = (os.path.join(ROOT, d) for d in ("clips", "refs", "audio3", "overlays2", "audio"))
TMP = os.path.join(ROOT, "clips", "kb"); os.makedirs(TMP, exist_ok=True)
OUT = os.path.join(ROOT, "thawani-tasnaa-alfarq-60s-4k-v2.mp4")
W, H, FPS, TOTAL, XF = 3840, 2160, 24, 60.0, 0.6


def run(cmd):
    subprocess.run(cmd, check=True)


# 1) camera moves on the stills -> 4K clips
KB = {  # name: (image, seconds, zoom expr, x expr, y expr)
    "k1": ("r1.png", 10, "1.0+0.10*on/{N}", "iw/2-(iw/zoom/2)+iw*0.03*on/{N}", "ih/2-(ih/zoom/2)"),       # push in toward teacher
    "k2": ("r2.png", 10, "1.12", "(iw-iw/zoom)*(1-on/{N})", "(ih-ih/zoom)/2"),                              # lateral pan
    "k3": ("r3.png", 10, "1.14-0.12*on/{N}", "iw/2-(iw/zoom/2)", "ih/2-(ih/zoom/2)"),                     # slow pull back
}
for name, (img, sec, z, x, y) in KB.items():
    out = f"{TMP}/{name}.mp4"
    if os.path.exists(out):
        continue
    N = sec * FPS
    vf = (f"scale=-2:{H*3//2}:flags=lanczos,crop={W*3//2}:{H*3//2},"
          f"zoompan=z='{z.format(N=N)}':x='{x.format(N=N)}':y='{y.format(N=N)}':d={N}:s={W}x{H}:fps={FPS},"
          f"format=yuv420p")
    run(["ffmpeg", "-y", "-loglevel", "error", "-loop", "1", "-i", f"{R}/{img}", "-vf", vf, "-frames:v", str(N),
         "-c:v", "libx264", "-preset", "fast", "-crf", "12", out])
    print("kb", name)

# 2) timeline: (source, in, length)
SEG = [
    (f"{TMP}/k1.mp4", 0, 10.0),   # scene 1: collapse in the corridor
    (f"{TMP}/k2.mp4", 0, 10.0),   # scene 2: confusion, calling for help
    (f"{C}/c2.mp4", 0.5, 5.5),     # scene 3: CPR training
    (f"{C}/c4.mp4", 4.5, 5.5),     # scene 3: bleeding control + students taking notes
    (f"{TMP}/k3.mp4", 0, 10.0),   # scene 4: certificates
    (f"{C}/c5.mp4", 0, 10.0),     # scene 5: passing it on
]
OVL = {"title": (1.0, 8.6), "s2": (10.6, 18.2), "s3": (20.0, 27.8), "s4": (29.6, 37.2), "s5": (39.0, 46.2),
       "end1": (52.6, TOTAL), "end4": (55.4, TOTAL), "end2": (56.4, TOTAL), "end3": (57.0, TOTAL)}
NAR = {"n1": (0.8, 1.0), "n2": (9.9, 1.0), "n3": (19.3, 1.0), "n4": (29.0, 1.0), "n5": (38.4, 1.0), "n6": (46.2, 1.04)}

inputs, fc = [], []
for src, ss, ln in SEG:
    inputs += ["-ss", str(ss), "-t", str(ln + 0.1), "-i", src]
for k in OVL:
    inputs += ["-loop", "1", "-framerate", str(FPS), "-t", str(TOTAL), "-i", f"{O}/{k}.png"]
for k in NAR:
    inputs += ["-i", f"{A}/{k}.mp3"]
inputs += ["-i", f"{M}/music.mp3"]

for i, (src, ss, ln) in enumerate(SEG):
    s = f"[{i}:v]"
    if src.endswith("c4.mp4"):  # neutralise the small red mark on the training arm
        fc.append(f"{s}split[r0][r1];[r1]huesaturation=hue=18:saturation=-0.85:intensity=0.15:colors=r:strength=100[ru];"
                  f"[r0]format=rgba,colorkey=0xC41414:similarity=0.155:blend=0.06[rk];[ru][rk]overlay[fix{i}]")
        s = f"[fix{i}]"
    fc.append(f"{s}scale={W}:{H}:flags=lanczos,fps={FPS},setsar=1,format=yuv420p,trim=0:{ln},setpts=PTS-STARTPTS[v{i}]")
prev, off = "v0", 0.0
for i in range(1, len(SEG)):
    off += SEG[i - 1][2] - XF
    fc.append(f"[{prev}][v{i}]xfade=transition=fade:duration={XF}:offset={off:.2f}[x{i}]")
    prev = f"x{i}"
clips_len = off + SEG[-1][2]
fc.append(f"[{prev}]tpad=stop_mode=clone:stop_duration={TOTAL-clips_len+0.2:.2f},trim=0:{TOTAL},"
          f"eq=contrast=1.04:saturation=1.05,vignette=angle=PI/5[base]")
fc.append(f"color=c=0x0b141b:s={W}x{H}:r={FPS}:d={TOTAL},format=yuva420p,colorchannelmixer=aa=0.84,"
          f"fade=t=in:st=50.6:d=1.8:alpha=1[dark]")
fc.append("[base][dark]overlay=shortest=1[b0]")
cur, base = "b0", len(SEG)
for k, (name, (t0, t1)) in enumerate(OVL.items()):
    fo = "" if t1 >= TOTAL else f",fade=t=out:st={t1-0.6:.2f}:d=0.6:alpha=1"
    fc.append(f"[{base+k}:v]format=rgba,fade=t=in:st={t0:.2f}:d=0.6:alpha=1{fo}[o{k}]")
    fc.append(f"[{cur}][o{k}]overlay=0:0:shortest=1[b{k+1}]")
    cur = f"b{k+1}"
fc.append(f"[{cur}]fade=t=in:st=0:d=0.8,fade=t=out:st={TOTAL-0.7}:d=0.7,format=yuv420p[vout]")

nb = base + len(OVL)
labels = []
for k, (name, (t, tempo)) in enumerate(NAR.items()):
    ms = int(t * 1000)
    tp = f"atempo={tempo}," if tempo != 1.0 else ""
    fc.append(f"[{nb+k}:a]aresample=48000,aformat=channel_layouts=stereo,{tp}adelay={ms}|{ms}[n{k}]")
    labels.append(f"[n{k}]")
fc.append(f"{''.join(labels)}amix=inputs={len(labels)}:normalize=0,apad,atrim=0:{TOTAL},highpass=f=80,"
          f"acompressor=threshold=-18dB:ratio=3:attack=5:release=120[voice]")
fc.append("[voice]asplit=2[vmix][vkey]")
mi = nb + len(NAR)
fc.append(f"[{mi}:a]aresample=48000,aformat=channel_layouts=stereo,atrim=0:{TOTAL},volume=0.42,"
          f"afade=t=in:st=0:d=1.2,afade=t=out:st={TOTAL-2.5}:d=2.5[mus]")
fc.append("[mus][vkey]sidechaincompress=threshold=0.03:ratio=6:attack=40:release=600[duck]")
fc.append("[vmix][duck]amix=inputs=2:normalize=0,loudnorm=I=-14:TP=-1.5:LRA=11[aout]")

print("clips length", round(clips_len, 2))
run(["ffmpeg", "-y", "-hide_banner", "-loglevel", "warning", "-stats", *inputs,
     "-filter_complex", ";".join(fc), "-map", "[vout]", "-map", "[aout]",
     "-c:v", "libx264", "-preset", "medium", "-crf", "18", "-profile:v", "high", "-level", "5.1",
     "-pix_fmt", "yuv420p", "-r", str(FPS), "-c:a", "aac", "-b:a", "320k", "-ar", "48000",
     "-movflags", "+faststart", "-t", str(TOTAL), OUT])
print("wrote", OUT)
