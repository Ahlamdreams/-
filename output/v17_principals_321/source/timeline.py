"""Leadership reel: spoken phrases, on-screen keyword captions, timings, scenes."""
import numpy as np, wave, json, os, re
HERE=os.path.dirname(os.path.abspath(__file__))
OFF=1.0
VOICE_LEN=59.126168
FPS=30
# (spoken text, start, end, gold keywords, on-screen caption)
PHRASES=[
 ("قائد المدرسة، هل تنتهي زيارتك الصفية بتقرير يُحفظ في الملف، ولا يتغيّر شيء؟",0,0,["الصفية…","الملف؟"],"زيارتك الصفية… تنتهي بتقرير في الملف؟"),
 ("الزيارة الصفية ليست تفتيشًا، بل فرصة لنمو المعلّم",0,0,["تفتيشًا…","لنمو"],"ليست تفتيشًا… بل فرصة لنمو المعلّم"),
 ("جرّب قاعدة: ثلاثة، اثنان، واحد، في لقائك بعد الزيارة",0,0,["٣-٢-١"],"جرّب قاعدة ٣-٢-١ بعد الزيارة"),
 ("ثلاث نقاط قوة: ابدأ بما أجاده المعلّم، بأمثلة محدّدة رأيتها",0,0,["قوة…"],"٣ نقاط قوة… بأمثلة محدّدة رأيتها"),
 ("سؤالان للتأمّل: بدل أن تقول له ماذا يفعل، اسأله",0,0,["للتأمّل…"],"٢ سؤالان للتأمّل… بدل أن تقول له ماذا يفعل"),
 ("ما الذي لاحظته على طلابك؟ وماذا ستغيّر لو أعدت الدرس؟",0,0,["لاحظته","ستغيّر"],"ما الذي لاحظته على طلابك؟ وماذا ستغيّر؟"),
 ("هدف واحد للتطوير: صغير وواضح، يتفق عليه معك، ويطبّقه في الأسبوع القادم",0,0,["هدف","واحد"],"١ هدف واحد للتطوير… صغير وواضح ومتفق عليه"),
 ("ثم تابع أثر هذا الهدف في زيارتك التالية",0,0,["تابع"],"ثم تابع أثر الهدف في زيارتك التالية"),
 ("هكذا تتحوّل الزيارة من حكم على المعلّم، إلى شراكة في تطويره",0,0,["شراكة"],"من حكم على المعلّم… إلى شراكة في تطويره"),
 ("فالقائد الملهم، لا يبحث عن الأخطاء، بل يصنع النمو",0,0,["الملهم","النمو"],"القائد الملهم لا يبحث عن الأخطاء… بل يصنع النمو"),
 ("احفظ الريلز، وشاركه مع قائد تعرفه، وأخبرنا: كيف تتابع معلّميك بعد الزيارة؟",0,0,["شاركه","تتابع"],"شاركه مع قائد تعرفه… كيف تتابع معلّميك؟"),
]
SCENES=[("المشكلة",0,1),("القاعدة",2,2),("٣ و٢",3,5),("١ والمتابعة",6,7),("الأثر",8,9),("الخلاصة",10,10)]
_tp=os.path.join(HERE,'phrase_times.json')
if os.path.exists(_tp):
    _T=json.load(open(_tp)); PHRASES=[(p[0],_T[i][0],_T[i][1],p[3],p[4]) for i,p in enumerate(PHRASES)]
def _letters(w): return len(re.sub(r'[ً-ْ؟!:…]','',w))
def compute(wav=os.path.join(HERE,'..','v17','voice.wav')):
    w=wave.open(wav); a=np.frombuffer(w.readframes(w.getnframes()),np.int16).astype(np.float32)/32768
    e=np.array([np.sqrt(np.mean(a[i:i+320]**2)) for i in range(0,len(a)-320,160)])
    th=max(np.percentile(e,30)*1.5,0.008); voiced=(e>th).astype(float)
    out=[]
    for (txt,t0,t1,hl,disp) in PHRASES:
        i0,i1=int(t0*100),int(t1*100); v=voiced[i0:i1]; cum=np.concatenate([[0],np.cumsum(v)]); cum/=max(cum[-1],1)
        words=disp.split(); wt=np.array([_letters(x)+1.5 for x in words],float); edges=np.concatenate([[0],np.cumsum(wt)])/wt.sum()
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
