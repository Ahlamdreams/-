import json, os, sys
from multiprocessing import Pool
sys.path.insert(0, '.')
def job(j):
    i, f, d, m = j
    out = f'anim/{i}.mp4'
    if os.path.exists(out): return i, 'skip'
    tmp = out + '.tmp.mp4'
    if m == 'col':
        import anim_collage; anim_collage.render(f, tmp, d); r = 'col'
    else:
        import anim_photo; r = anim_photo.render(f, tmp, d, m, 1 if hash(i) % 2 else -1)
    os.rename(tmp, out); return i, r
if __name__ == '__main__':
    jobs = json.load(open('anim/jobs.json'))
    jobs.sort(key=lambda j: -j[2])
    with Pool(4) as p:
        for r in p.imap_unordered(job, jobs): print(*r, flush=True)
    print('ALLDONE', flush=True)
