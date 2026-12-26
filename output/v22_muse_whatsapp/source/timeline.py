"""Leadership reel: spoken phrases, on-screen keyword captions, timings, scenes."""
import numpy as np, wave, json, os, re
HERE=os.path.dirname(os.path.abspath(__file__))
OFF=1.0
VOICE_LEN=61.707234
FPS=30
# (spoken text, start, end, gold keywords, on-screen caption)
PHRASES=[
 ("هذا الكائن الفروي اللطيف ظهر في واتساب واسمه ميوز",0,0,["Muse"],"هذا الكائن اللطيف في واتسابك… اسمه Muse"),
 ("ما الفرق بينه وبين ميتا إي آي؟ ميتا إي آي يجيب على أسئلتك",0,0,["يجيب"],"الفرق؟ Meta\u00a0AI يجيب على أسئلتك"),
 ("أما ميوز فوكيل ذكي مصمم لينجز المهام عنك",0,0,["ينجز"],"أما Muse… فوكيل ذكي ينجز المهام عنك"),
 ("جرب معه هذه الأوامر الأربعة",0,0,["الأربعة"],"جرّب معه هذه الأوامر الأربعة"),
 ("الأول نظم أسبوعي أعطه مواعيدك واطلب جدولًا مرتبًا حسب الأولوية",0,0,["«نظّم","أسبوعي»"],"١. «نظّم أسبوعي» جدول حسب الأولوية"),
 ("الثاني جهز استطلاعًا لاختيار موعد اجتماع أولياء الأمور بثلاثة خيارات",0,0,["«جهّز","استطلاعًا»"],"٢. «جهّز استطلاعًا» لموعد اجتماع أولياء الأمور"),
 ("الثالث اكتب تذكيرًا رسالة لطيفة بموعد الاختبار جاهزة للإرسال في القروب",0,0,["«اكتب","تذكيرًا»"],"٣. «اكتب تذكيرًا» بموعد الاختبار للقروب"),
 ("الرابع خطط درسًا نشاطًا تفاعليًا لمدة عشر دقائق عن أي موضوع",0,0,["«خطّط","درسًا»"],"٤. «خطّط درسًا» نشاط تفاعلي ١٠ دقائق"),
 ("وإن لم يظهر عندك ميوز بعد فهذه الأوامر تعمل أيضًا مع ميتا إي آي",0,0,["Meta\u00a0AI"],"لم يظهر عندك؟ الأوامر تعمل مع Meta\u00a0AI"),
 ("وتذكر امنحه الصلاحيات التي تحتاجها فقط ولا تشاركه بيانات طلابك",0,0,["بقدر","الحاجة…"],"صلاحيات بقدر الحاجة… ولا بيانات طلاب"),
 ("احفظ الفيديو وجرب الأوامر الآن واكتب لنا ما أول مهمة ستعطيها لميوز؟",0,0,["وجرّب","ستعطيها؟"],"احفظ وجرّب الآن… ما أول مهمة ستعطيها؟"),
]
SCENES=[("تعرّف عليه",0,0),("الفرق",1,2),("الأوامر",3,7),("تنبيه",8,9),("جرّب الآن",10,10)]
_tp=os.path.join(HERE,'phrase_times.json')
if os.path.exists(_tp):
    _T=json.load(open(_tp)); PHRASES=[(p[0],_T[i][0],_T[i][1],p[3],p[4]) for i,p in enumerate(PHRASES)]
def _letters(w): return len(re.sub(r'[ً-ْ؟!:…]','',w))
def compute(wav=os.path.join(HERE,'..','v22','voice.wav')):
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
