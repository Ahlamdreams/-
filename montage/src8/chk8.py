import build8, subprocess
from spec8 import CHAPS
T=build8.timing(); print('total',round(T,2))
def du(n): return float(subprocess.run(['ffprobe','-v','error','-show_entries','format=duration','-of','csv=p=0',f'vox/ch/{n}.wav'],capture_output=True,text=True).stdout)
I=[]
for cn,sh in CHAPS:
    print(cn, round(sum(s['d']-s['xfd'] for s in sh),2))
    for s in sh:
        if s.get('v'): I.append((s['T']+0.1,s['T']+s['d']-0.1,'V'+s['key']))
        if 'nar' in s: n,dl=s['nar']; a=s['T']+dl; I.append((a,a+du(n),n+'@'+s['key']))
I.sort()
for i in range(len(I)):
    for j in range(i+1,len(I)):
        if I[j][0]<I[i][1]-0.02: print('OVERLAP',I[i],I[j],round(I[i][1]-I[j][0],2))
