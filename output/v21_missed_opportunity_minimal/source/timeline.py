"""Leadership reel: spoken phrases, on-screen keyword captions, timings, scenes."""
import numpy as np, wave, json, os, re
HERE=os.path.dirname(os.path.abspath(__file__))
OFF=1.0
VOICE_LEN=54.910204
FPS=30
# (spoken text, start, end, gold keywords, on-screen caption)
PHRASES=[
 ("هل حزنت يومًا على فرصة فاتتك؟",0,0,["حزنت","فاتتك؟"],"هل حزنت يومًا على فرصة فاتتك؟"),
 ("وظننت أنها كانت الفرصة الوحيدة وأن الأبواب أغلقت بعدها؟",0,0,["الوحيدة…"],"ظننتها الفرصة الوحيدة… وأُغلقت الأبواب؟"),
 ("تمهّل",0,0,["تمهّل…"],"تمهّل…"),
 ("فبعض الفرص تذهب لتفسح المكان لما هو أجمل منها",0,0,["أجمل"],"بعض الفرص تذهب… ليأتي ما هو أجمل"),
 ("والفرصة التي فاتتك ربما لم تكن لك",0,0,["لك"],"ربما لم تكن لك"),
 ("أو ربما علمتك ما لم تكن لتتعلمه بدونها",0,0,["علّمتك"],"أو علّمتك ما لم تكن لتتعلمه"),
 ("وكم من باب أغلق ففتح الله بعده أبوابًا لم تكن في الحسبان",0,0,["أبوابًا"],"كم من باب أُغلق… ففتح الله بعده أبوابًا"),
 ("السر ليس في الفرصة التي ذهبت بل فيك أنت",0,0,["فيك","أنت"],"السر ليس في الفرصة… بل فيك أنت"),
 ("في استعدادك وفي قابليتك لاغتنام الفرصة القادمة",0,0,["استعدادك…","وقابليتك"],"استعدادك… وقابليتك لاغتنام القادمة"),
 ("فلا تطل الوقوف عند الباب الذي أغلق حتى لا تفوتك الأبواب التي تفتح",0,0,["المغلق"],"لا تُطل الوقوف عند الباب المغلق"),
 ("ما دمت مستعدًا فالفرص لا تنتهي",0,0,["تنتهي"],"ما دمت مستعدًا… فالفرص لا تنتهي"),
 ("اكتب لنا في التعليقات فرصة فاتتك ثم جاءك بعدها ما هو أجمل؟",0,0,["الأجمل؟"],"فرصة فاتتك… ثم جاءك الأجمل؟"),
]
SCENES=[("الفرصة الفائتة",0,2),("ما هو أجمل",3,5),("الأبواب",6,6),("السر فيك",7,9),("الخلاصة",10,11)]
_tp=os.path.join(HERE,'phrase_times.json')
if os.path.exists(_tp):
    _T=json.load(open(_tp)); PHRASES=[(p[0],_T[i][0],_T[i][1],p[3],p[4]) for i,p in enumerate(PHRASES)]
def _letters(w): return len(re.sub(r'[ً-ْ؟!:…]','',w))
def compute(wav=os.path.join(HERE,'..','v19','voice.wav')):
    w=wave.open(wav); a=np.frombuffer(w.readframes(w.getnframes()),np.int16).astype(np.float32)/32768
    e=np.array([np.sqrt(np.mean(a[i:i+320]**2)) for i in range(0,len(a)-320,160)])
    th=max(np.percentile(e,30)*1.5,0.008); voiced=(e>th).astype(float)
    out=[]
    for (txt,t0,t1,hl,disp) in PHRASES:
        i0,i1=int(t0*100),int(t1*100); v=voiced[i0:i1]; cum=np.concatenate([[0],np.cumsum(v)]); cum/=max(cum[-1],1)
        words=disp.split(' '); wt=np.array([_letters(x)+1.5 for x in words],float); edges=np.concatenate([[0],np.cumsum(wt)])/wt.sum()
        span=0.8 if disp!=txt else 1.0
        ws=[]
        for j,wd in enumerate(words):
            s=t0+np.searchsorted(cum,edges[j]*span+1e-6)/100; en=t0+np.searchsorted(cum,edges[j+1]*span-1e-6)/100
            ws.append(dict(word=wd,start=round(float(s)+OFF,3),end=round(float(en)+OFF,3),key=wd in hl))
        out.append(dict(text=txt,caption=disp,start=round(t0+OFF,3),end=round(t1+OFF,3),words=ws))
    return out
if __name__=='__main__':
    P=compute(); json.dump(dict(offset=OFF,phrases=P,scenes=SCENES),open(os.path.join(HERE,'timings.json'),'w'),ensure_ascii=False,indent=1)
    for i,p in enumerate(P): print(i,p['start'],p['end'],' | '.join(f"{w['word']}@{w['start']}" for w in p['words']))
