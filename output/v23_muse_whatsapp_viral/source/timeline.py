"""Leadership reel: spoken phrases, on-screen keyword captions, timings, scenes."""
import numpy as np, wave, json, os, re
HERE=os.path.dirname(os.path.abspath(__file__))
OFF=1.0
VOICE_LEN=54.785873
FPS=30
# (spoken text, start, end, gold keywords, on-screen caption)
PHRASES=[
 ("تنظيم أسبوعك وكتابة رسائل أولياء الأمور تأخذ منك ساعة؟",0,0,["ساعة؟"],"أسبوعك ورسائل أولياء الأمور… تأخذ ساعة؟"),
 ("مع ميوز في واتساب أمر واحد وثوان معدودة",0,0,["أمر","واحد"],"مع Muse… أمر واحد وثوانٍ معدودة!"),
 ("هذا الكائن اللطيف هو ميوز وكيل ذكي ينجز المهام عنك اضغط على أيقونته في واتساب واكتب له",0,0,["ينجز","اضغط"],"Muse وكيل ذكي ينجز عنك… اضغط أيقونته واكتب له"),
 ("وجرب هذه الأوامر الأربعة",0,0,["الأربعة"],"جرّب هذه الأوامر الأربعة"),
 ("الأول نظم أسبوعي وسيرتب مواعيدك حسب الأولوية",0,0,["«نظّم","أسبوعي»"],"١. «نظّم أسبوعي» حسب الأولوية"),
 ("الثاني جهز استطلاعًا لموعد اجتماع أولياء الأمور بثلاثة خيارات",0,0,["«جهّز","استطلاعًا»"],"٢. «جهّز استطلاعًا» لاجتماع أولياء الأمور"),
 ("الثالث اكتب تذكيرًا لطيفًا بموعد الاختبار جاهزًا للقروب",0,0,["«اكتب","تذكيرًا»"],"٣. «اكتب تذكيرًا» بموعد الاختبار"),
 ("الرابع خطط درسًا نشاطًا تفاعليًا لمدة عشر دقائق",0,0,["«خطّط","درسًا»"],"٤. «خطّط درسًا» نشاط ١٠ دقائق"),
 ("لم يظهر عندك ميوز بعد الأوامر نفسها تعمل مع ميتا إي آي ولا تشاركه بيانات طلابك",0,0,["Meta\u00a0AI…","بيانات"],"لم يظهر؟ تعمل مع Meta\u00a0AI… ولا تشاركه بيانات طلابك"),
 ("احفظ الفيديو وجرب الآن واكتب لنا ما أول مهمة ستعطيها لميوز؟",0,0,["وجرّب","ستعطيها؟"],"احفظ وجرّب الآن… ما أول مهمة ستعطيها؟"),
]
SCENES=[("قبل وبعد",0,1),("جرّبه",2,7),("تنبيه",8,8),("جرّب الآن",9,9)]
_tp=os.path.join(HERE,'phrase_times.json')
if os.path.exists(_tp):
    _T=json.load(open(_tp)); PHRASES=[(p[0],_T[i][0],_T[i][1],p[3],p[4]) for i,p in enumerate(PHRASES)]
def _letters(w): return len(re.sub(r'[ً-ْ؟!:…]','',w))
def compute(wav=os.path.join(HERE,'..','v23','voice.wav')):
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
