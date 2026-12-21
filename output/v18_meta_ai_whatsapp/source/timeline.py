"""Leadership reel: spoken phrases, on-screen keyword captions, timings, scenes."""
import numpy as np, wave, json, os, re
HERE=os.path.dirname(os.path.abspath(__file__))
OFF=1.0
VOICE_LEN=69.358005
FPS=30
# (spoken text, start, end, gold keywords, on-screen caption)
PHRASES=[
 ("هذه الدائرة الملوّنة في واتسابك، هل تعرف أنها مساعد ذكي يعمل من أجلك؟",0,0,["الملوّنة","ذكي"],"الدائرة الملوّنة في واتسابك… مساعد ذكي يعمل لأجلك؟"),
 ("اسمه Meta AI، مساعد ذكاء اصطناعي داخل واتساب، مجاني، وتحادثه كما تحادث أي شخص",0,0,["مجاني"],"اسمه Meta\u00a0AI مساعد ذكي مجاني داخل واتساب"),
 ("إليك ستة أشياء يمكنك أن تفعلها به",0,0,["٦"],"إليك ٦ أشياء تفعلها به"),
 ("أولًا: اسأله أي سؤال، واطلب منه أن يشرح الإجابة لطفل",0,0,["اسأله"],"١. اسأله أي سؤال… واطلب شرحًا لطفل"),
 ("ثانيًا: ذاكر مع ابنك: اطلب منه أن يشرح الكسور بمثال من البيتزا",0,0,["ذاكر"],"٢. ذاكر مع ابنك… الكسور بمثال البيتزا"),
 ("ثالثًا: اكتب رسالة جاهزة: رسالة لطيفة لولي أمر، أو رسالة رسمية للإدارة",0,0,["رسالة"],"٣. رسالة جاهزة… لولي أمر أو للإدارة"),
 ("رابعًا: لخّص أي نص طويل في ثلاث نقاط",0,0,["لخّص"],"٤. لخّص أي نص طويل في ٣ نقاط"),
 ("خامسًا: ترجم أي جملة إلى أي لغة",0,0,["ترجم"],"٥. ترجم أي جملة إلى أي لغة"),
 ("سادسًا: داخل أي قروب، اكتب علامة المنشن، ثم Meta AI، فيجيب الجميع في نفس المحادثة",0,0,["قروب…"],"٦. داخل أي قروب… منشن Meta\u00a0AI فيجيب الجميع"),
 ("ونصيحة ذهبية: راجع إجاباته دائمًا، ولا تشاركه بيانات شخصية أو معلومات طلابك",0,0,["راجع","بياناتك"],"راجع إجاباته دائمًا… ولا تشاركه بياناتك"),
 ("احفظ الريلز، وأرسله لقروب العائلة أو قروب المعلمين، وأخبرنا: ما أول شيء ستسأله؟",0,0,["أرسله","ستسأله؟"],"أرسله لقروب العائلة أو المعلمين… ما أول شيء ستسأله؟"),
]
SCENES=[("التعريف",0,1),("الاستخدامات",2,2),("التطبيق",3,8),("نصيحة",9,9),("الخلاصة",10,10)]
_tp=os.path.join(HERE,'phrase_times.json')
if os.path.exists(_tp):
    _T=json.load(open(_tp)); PHRASES=[(p[0],_T[i][0],_T[i][1],p[3],p[4]) for i,p in enumerate(PHRASES)]
def _letters(w): return len(re.sub(r'[ً-ْ؟!:…]','',w))
def compute(wav=os.path.join(HERE,'..','v18','voice.wav')):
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
