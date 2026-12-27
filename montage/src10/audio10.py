import json, subprocess, os, sys
import numpy as np
import build10 as build3
from spec10 import CHAPS
build3.timing(); SRC = build3.SRC
SR = 48000
L = json.load(open('vlen10.json')) if os.path.exists('vlen10.json') else 289.73
N = int((L + 0.5) * SR)

def load(f, extra=[], af=None, ss=None, t=None):
    cmd = ['ffmpeg', '-v', 'error']
    if ss is not None: cmd += ['-ss', str(ss)]
    if t is not None: cmd += ['-t', str(t)]
    cmd += ['-i', f]
    if af: cmd += ['-af', af]
    cmd += ['-ac', '2', '-ar', str(SR), '-f', 'f32le', '-']
    b = subprocess.run(cmd, capture_output=True).stdout
    return np.frombuffer(b, np.float32).reshape(-1, 2).copy()

speech = np.zeros((N, 2), np.float32); sfx = np.zeros((N, 2), np.float32)
act = []  # speech intervals
def place(buf, a, t, g=1.0):
    i = int(t * SR); j = min(N, i + len(a))
    if j > i: buf[i:j] += a[:j - i] * g

shots = [s for _, sh in CHAPS for s in sh]
for k, s in enumerate(shots):
    nxt = shots[k + 1]['xfd'] if k + 1 < len(shots) else 0
    if s.get('v'):
        de = s['d'] - nxt - 0.02
        g = s.get('gain', 1)
        af = (f"volume={g},highpass=f=90,lowpass=f=9000,afftdn=nf=-28,loudnorm=I=-15:TP=-1.5:LRA=7,"
              f"afade=t=in:d=0.05,afade=t=out:st={max(0, de-0.15):.3f}:d=0.15")
        a = load(SRC[s['id']]['f'], af=af, ss=s['ss'], t=de)
        place(speech, a, s['T']); act.append((s['T'], s['T'] + len(a) / SR, 'V:' + s['key']))
    if s.get('vo'):
        vid, vss, vdu, vdl = s['vo']
        af = (f"highpass=f=90,lowpass=f=9000,afftdn=nf=-28,loudnorm=I=-15:TP=-1.5:LRA=7,"
              f"afade=t=in:d=0.05,afade=t=out:st={max(0, vdu-0.2):.3f}:d=0.2")
        a = load(SRC[vid]['f'], af=af, ss=vss, t=vdu)
        place(speech, a, s['T'] + vdl); act.append((s['T'] + vdl, s['T'] + vdl + len(a) / SR, 'VO:' + s['key']))
    if s.get('nar'):
        n, dl = s['nar']
        a = load(f'vox/ch/{n}.wav')
        place(speech, a, s['T'] + dl); act.append((s['T'] + dl, s['T'] + dl + len(a) / SR, 'N:' + n))
    if s.get('nar2'):
        n, dl = s['nar2']
        a = load(f'vox/ch/{n}.wav')
        place(speech, a, s['T'] + dl); act.append((s['T'] + dl, s['T'] + dl + len(a) / SR, 'N:' + n))
    for nm, dl in s.get('sfx', []):
        a = load(f'{nm}.wav')
        place(sfx, a, max(0, s['T'] + dl), 0.35 if nm == 'whoosh' else 0.4)

act.sort()
for a, b in zip(act, act[1:]):
    if b[0] < a[1] - 0.05: print('OVERLAP', a, b)
print('speech segments', len(act), 'last end', round(act[-1][1], 2), 'L', L)

# music: align ending with video end
mus = load('music3.mp3', af='loudnorm=I=-17:TP=-2', ss=max(0, 300.02 - L))
mus = mus[:N] if len(mus) >= N else np.pad(mus, ((0, N - len(mus)), (0, 0)))
# ducking curve from speech intervals
g = np.ones(N, np.float32)
duck = 10 ** (-13 / 20)
for a, b, _ in act:
    i = max(0, int((a - 0.25) * SR)); j = min(N, int((b + 0.35) * SR)); g[i:j] = duck
# smooth (ramps ~0.35s) via moving average
w = int(0.35 * SR); c = np.cumsum(np.insert(g, 0, 0)); gs = (c[w:] - c[:-w]) / w
g = np.concatenate([np.full(w // 2, gs[0]), gs, np.full(N - len(gs) - w // 2, gs[-1])]).astype(np.float32)
base = 10 ** (-5 / 20)
mus *= (g * base)[:, None]
# fade music in/out
fi = int(1.0 * SR); mus[:fi] *= np.linspace(0, 1, fi)[:, None]
fo = int(2.5 * SR); mus[-fo:] *= np.linspace(1, 0, fo)[:, None]
mix = speech + mus + sfx
mix.astype(np.float32).tofile('aud3/mix10.f32')
subprocess.run(['ffmpeg', '-v', 'error', '-y', '-f', 'f32le', '-ar', str(SR), '-ac', '2', '-i', 'aud3/mix10.f32',
                '-af', 'loudnorm=I=-15:TP=-1.5:LRA=11,alimiter=limit=0.89', '-ar', '48000', '-c:a', 'pcm_s16le', 'aud3/mix10.wav'])
print('audio done')
