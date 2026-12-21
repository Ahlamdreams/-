#!/usr/bin/env python3
"""Assemble «ثوانٍ تصنع الفرق» : 6 clips + Arabic overlays + narration + music -> 4K 60 s MP4."""
import subprocess, sys, os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
C, A, O = (os.path.join(ROOT, d) for d in ("clips", "audio", "overlays"))
OUT = os.path.join(ROOT, sys.argv[1] if len(sys.argv) > 1 else "thawani-tasnaa-alfarq-4k.mp4")

W, H, FPS = 3840, 2160, 24
XF = 0.8           # crossfade length
CL = 10.0          # clip length
TOTAL = 60.0

# overlay name -> (in, out); fades 0.6 s
OVL = {
    "title": (1.0, 7.8), "s2": (10.5, 17.2), "s3": (19.7, 26.4),
    "s4": (28.9, 35.6), "s5": (38.1, 44.8), "s6": (47.3, 51.8),
    "end1": (54.0, TOTAL), "end2": (55.6, TOTAL), "end3": (56.8, TOTAL),
}
# narration name -> start time
NAR = {"n1": 0.6, "n2": 9.8, "n3": 19.4, "n4": 28.2, "n5": 37.3, "n6": 47.0}

inputs, fc = [], []
for i in range(1, 7):
    inputs += ["-i", f"{C}/c{i}.mp4"]
for name in OVL:
    inputs += ["-loop", "1", "-framerate", str(FPS), "-t", str(TOTAL), "-i", f"{O}/{name}.png"]
for name in NAR:
    inputs += ["-i", f"{A}/{name}.mp3"]
inputs += ["-i", f"{A}/music.mp3"]

# normalise clips
for i in range(6):
    src = f"[{i}:v]"
    if i == 3:  # clip 4: neutralise the small saturated-red mark on the training arm (no blood on screen)
        fc.append(f"{src}split[r0][r1];[r1]huesaturation=hue=18:saturation=-0.85:intensity=0.15:colors=r:strength=100[ru];"
                  f"[r0]format=rgba,colorkey=0xC41414:similarity=0.155:blend=0.06[rk];[ru][rk]overlay[c4fix]")
        src = "[c4fix]"
    fc.append(f"{src}scale={W}:{H}:flags=lanczos,fps={FPS},setsar=1,format=yuv420p,trim=0:{CL},setpts=PTS-STARTPTS[v{i}]")
# crossfade chain
prev, off = "v0", 0.0
for i in range(1, 6):
    off += CL - XF
    trans = "fade" if i != 5 else "fadeblack"
    fc.append(f"[{prev}][v{i}]xfade=transition={trans}:duration={XF}:offset={off:.2f}[x{i}]")
    prev = f"x{i}"
clips_len = off + CL  # 56 s
pad = TOTAL - clips_len + 0.1
# hold last frame, light grade + vignette
fc.append(f"[{prev}]tpad=stop_mode=clone:stop_duration={pad:.2f},trim=0:{TOTAL},"
          f"eq=contrast=1.04:saturation=1.06,vignette=angle=PI/5[base]")
# end-card darkening: black layer fading in 52.5 -> 54
fc.append(f"color=c=0x0b141b:s={W}x{H}:r={FPS}:d={TOTAL},format=yuva420p,"
          f"colorchannelmixer=aa=0.82,fade=t=in:st=52.5:d=1.5:alpha=1[dark]")
fc.append("[base][dark]overlay=shortest=1[b0]")
cur = "b0"
for k, (name, (t0, t1)) in enumerate(OVL.items()):
    idx = 6 + k
    fo = "" if t1 >= TOTAL else f",fade=t=out:st={t1-0.6:.2f}:d=0.6:alpha=1"
    fc.append(f"[{idx}:v]format=rgba,fade=t=in:st={t0:.2f}:d=0.6:alpha=1{fo}[o{k}]")
    fc.append(f"[{cur}][o{k}]overlay=0:0:shortest=1[b{k+1}]")
    cur = f"b{k+1}"
fc.append(f"[{cur}]fade=t=in:st=0:d=0.8,fade=t=out:st={TOTAL-0.8}:d=0.8,format=yuv420p[vout]")

# audio
base = 6 + len(OVL)
nlabels = []
for k, (name, t) in enumerate(NAR.items()):
    ms = int(t * 1000)
    fc.append(f"[{base+k}:a]aresample=48000,aformat=channel_layouts=stereo,adelay={ms}|{ms},volume=1.0[n{k}]")
    nlabels.append(f"[n{k}]")
fc.append(f"{''.join(nlabels)}amix=inputs={len(nlabels)}:normalize=0,apad,atrim=0:{TOTAL},"
          f"highpass=f=80,acompressor=threshold=-18dB:ratio=3:attack=5:release=120[voice]")
fc.append("[voice]asplit=2[vmix][vkey]")
mi = base + len(NAR)
fc.append(f"[{mi}:a]aresample=48000,aformat=channel_layouts=stereo,atrim=0:{TOTAL},volume=0.42,"
          f"afade=t=in:st=0:d=1.2,afade=t=out:st={TOTAL-2.5}:d=2.5[mus]")
fc.append("[mus][vkey]sidechaincompress=threshold=0.03:ratio=6:attack=40:release=600[duck]")
fc.append("[vmix][duck]amix=inputs=2:normalize=0,loudnorm=I=-14:TP=-1.5:LRA=11[aout]")

cmd = ["ffmpeg", "-y", "-hide_banner", "-loglevel", "warning", "-stats", *inputs,
       "-filter_complex", ";".join(fc), "-map", "[vout]", "-map", "[aout]",
       "-c:v", "libx264", "-preset", "medium", "-crf", "17", "-profile:v", "high", "-level", "5.1",
       "-pix_fmt", "yuv420p", "-r", str(FPS), "-c:a", "aac", "-b:a", "320k", "-ar", "48000",
       "-movflags", "+faststart", "-t", str(TOTAL), OUT]
print("clips length", clips_len)
subprocess.run(cmd, check=True)
print("wrote", OUT)
