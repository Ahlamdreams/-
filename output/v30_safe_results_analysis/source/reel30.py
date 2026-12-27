# Reel v27: Muse in WhatsApp — full-bleed story style (framed night opener, coloured scenes, bold transitions, single closing scene)
import sys,os,math,subprocess,numpy as np,cairo
HERE=os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0,HERE+'/../v26code'); sys.path.insert(0,HERE+'/../v27code')
import reel26 as N
from reel26 import (R,B,W,H,FPS,cl,seg,eo,eio,back,lerp,circle,rrect,poly,radial,sprite,blit,mi,pop_ring,LBLUE,LGOLD,GOLD,
                    S_,G,sparkles,NAVY,BLUEC,text_line,top_logo,bottom_handle,init,sky,IV,GL)
from render import (fluffy,hidden_list,wa_phone,wa_wall,wa_header,wa_input,wa_bubble,ticks,hand,ripple,result,CMDS,ring,ban,
                    icon_disc,WA_TXT,WA_GRAY)
CMDS=[('أضف عمود الرمز',0xe145),('جدول المفتاح',0xe0da),('احذف الأسماء',0xe872),('اكتب طلبك',0xe0b7),('أعد الأسماء',0xe8b6)]
from PIL import Image
from render import rgba
from multiprocessing import Pool
TEMPO=1.04; OFF=1.4; VOICE_LEN=60.08
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.6; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B,N): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=740
CXC=600
L=[(0, 7.36), (7.92, 17.92), (18, 26.48), (26.56, 34), (34.08, 42.16), (42.24, 54.32), (54.4, 58.88), (58.92, 62.48)]
def ls(i): return T(L[i][0])
def le(i): return T(L[i][1])
SC=[0,ls(1)-0.3,ls(2)-0.25,ls(3)-0.25,ls(4)-0.25,ls(5)-0.25,ls(6)-0.3]
KINDS=[None,'burst','diag','push','zoom','diag','doors']
PAL={1:((0.03,0.42,0.46),(0.05,0.62,0.6)),2:((0.22,0.10,0.42),(0.42,0.18,0.55)),3:((0.86,0.36,0.34),(0.98,0.58,0.42)),
     4:((0.10,0.32,0.78),(0.30,0.62,0.98)),5:((0.06,0.48,0.30),(0.20,0.70,0.45)),6:((0.92,0.48,0.10),(1.0,0.70,0.30)),7:((0.45,0.10,0.32),(0.72,0.22,0.42))}
def colorbg(x,i,t):
    N.BGS[i]=PAL[i]; N.colorbg(x,i,t)
def tl(x,words,y,t0,t,**k): text_line(x,words,y,t0-0.08,t,cx=k.pop('cx',CXC),**k)
def side_cmds(x,t):
    s0,s1=SIDE
    a=eo(seg(t,SC[s0]-0.3,SC[s0]+0.3))*(1-eio(seg(t,SC[s1]+0.1,SC[s1]+0.6)))
    if a<=0: return
    n=len(CMDS); ys=[520+i*(800/(n-1)) for i in range(n)]
    poly(x,[(112,ys[0]),(112,ys[-1])],(1,0.9,0.6,1),0.35*a,fill=False,lw=3,close=False)
    for i,y in enumerate(ys):
        on=t>=SC[s0+i]; k=seg(t,SC[s0+i],SC[s0+i]+0.6)
        r=lerp(30,40,eo(k)) if on else 28
        circle(x,112,y,r,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,mi(CMDS[i][1],int(r*1.1),(14,32,80) if on else (60,70,110)),112,y,1,a)
        if on: pop_ring(x,112,y,56,k,a)
SIDE=(1,6)
# ---------- scenes ----------
NV=(14,32,80); INKF=(0.06,0.13,0.31,1)
AD=str.maketrans('0123456789','٠١٢٣٤٥٦٧٨٩')
def ar(v): return str(v).translate(AD)
def panel(x,y0,h,a=1,w=760,cx=None):
    cx=CXC if cx is None else cx
    rrect(x,cx-w/2+6,y0+10,w,h,40,(0,0,0,1),0.15*a); rrect(x,cx-w/2,y0,w,h,40,(1,1,1,1),0.97*a)
def step_badge(x,i,t,t0):
    kn=back(seg(t,t0-0.1,t0+0.35))
    if kn>0:
        x.save(); x.translate(CXC-300,330); x.scale(S_(kn),S_(kn)); circle(x,0,0,62,LGOLD,1); blit(x,sprite("١٢٣٤٥٦"[i],70,NAVY,b'Black'),0,-4,1,1); x.restore()
def chip(x,cx,cy,txt,k,bg=(1,1,1,1),fg=(14,32,80),size=36,ic=None):
    if k<=0: return
    sp=sprite(txt,size,fg,b'Black'); w=sp['adv']+(110 if ic else 70); h=size*2.1
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k)); rrect(x,-w/2,-h/2,w,h,h/2,bg,1)
    if ic: blit(x,mi(ic,int(size*1.1),fg),w/2-40,0,1,1); blit(x,sp,-20,-3,1,1)
    else: blit(x,sp,0,-3,1,1)
    x.restore()
def bubble_q(x,t,t0,l1,l2,w1,w2,key):
    kq=back(seg(t,t0-0.1,t0+0.4),1.3)
    if kq>0:
        x.save(); x.translate(540,1240); x.scale(S_(kq),S_(kq))
        rrect(x,-430,-110,860,220,50,(1,1,1,1),0.96); poly(x,[(-220,106),(-260,170),(-150,106)],(1,1,1,1),0.96); x.restore()
        tl(x,l1,1190,w1,t,size=68,col=NAVY,key=key,keycol=BLUEC,cx=540)
        tl(x,l2,1290,w2,t,size=68,col=NAVY,cx=540)
NAMES=["ريم","هند","سلمى","جود","لين"]; SCO=[88,64,45,92,71]
def table(x,t,y0,cols,a=1,collapse=None):
    # cols: list of (header, values, x, alpha_fn)
    for hdr,vals,cx,al,colr in cols:
        if al<=0: continue
        blit(x,sprite(hdr,30,(110,120,150),b'Black'),cx,y0,1,a*al)
        for j,v in enumerate(vals):
            if v is None: continue
            vv,va=v
            if va>0: blit(x,sprite(vv,36,colr,b'Black'),cx,y0+80+j*96,1,a*al*va)
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.5,1.4))
    if k>0:
        x.save(); x.translate(540,720); x.scale(S_(k),S_(k))
        radial(x,0,0,360,GOLD,0.25)
        # sheet + shield
        rrect(x,-230,-200,380,400,30,(1,1,1,1),0.96); rrect(x,-230,-200,380,70,30,(0.16,0.36,0.85,1),1); x.rectangle(-230,-160,380,30); rgba((0.16,0.36,0.85,1),1,x); x.fill()
        for j in range(4):
            y=-90+j*68; rrect(x,-40,y,160,22,11,(0.82,0.85,0.92,1),1); rrect(x,-200,y,90,22,11,(0.9,0.92,0.96,1),1)
        ks=back(seg(t,T(3.84)-0.1,T(3.84)+0.4))
        if ks>0:
            x.save(); x.translate(150,120); x.scale(S_(ks),S_(ks)); circle(x,0,0,100,LGOLD,1); blit(x,mi(0xe897,110,NAVY),0,0,1,1); x.restore()
            pop_ring(x,150,120,120,seg(t,T(3.84),T(3.84)+0.6),1)
        x.restore()
    for j in range(5):
        kk=back(seg(t,T(6)+0.12*j,T(6)+0.4+0.12*j))
        if kk>0: x.save(); x.translate(340+j*100,1000); x.scale(S_(kk),S_(kk)); circle(x,0,0,36,LGOLD if j==0 else (1,1,1,1),1 if j==0 else 0.85); blit(x,sprite(ar(j+1),36,NAVY,b'Black'),0,-3,1,1); x.restore()
    tl(x,["هل","تحلّل","نتائج","طلابك","بالذكاء","الاصطناعي؟"],1150,ls(0),t,size=68,col=IV,key="بالذكاء",keycol=GL,cx=540)
    tl(x,["الطريقة","الآمنة…","خطوة","بخطوة"],1280,T(3.84),t,size=94,col=GL,key="الآمنة…",keycol=IV,cx=540)
def s1(x,t):
    colorbg(x,1,t); t0=ls(1); step_badge(x,0,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,460,620)
    e=eio(seg(t,T(8.92),T(9.9)))
    xn=lerp(CXC+130,CXC+230,e); xs=lerp(CXC-130,CXC-240,e)
    if e>0: rrect(x,CXC-95,480,190,580*e,24,(1,0.93,0.7,1),1)
    times=[T(13.72),T(15.08),T(16.44),T(16.9),T(17.3)]
    table(x,t,510,[("الاسم",[(n,1) for n in NAMES],xn,1,NV),
                   ("الرمز",[(f"طالبة {ar(j+1)}",eio(seg(t,tm,tm+0.35))) for j,tm in enumerate(times)],CXC,e,(16,60,170)),
                   ("الدرجة",[(ar(s),1) for s in SCO],xs,1,(60,70,100))])
    for j in range(6): poly(x,[(CXC-350,550+j*96),(CXC+350,550+j*96)],(0.9,0.91,0.94,1),1,fill=False,lw=2,close=False)
    x.restore()
    chip(x,CXC+250,450,"عمود جديد",back(seg(t,T(9.28),T(9.8))),bg=LGOLD,size=30,ic=0xe145)
    blit(x,sprite("أسماء افتراضية للتوضيح",24,(255,255,254),b'Bold'),CXC,1115,1,0.8*k)
    tl(x,["أولًا:","أضف","عمود","الرمز"],1330,t0,t,size=88,col=IV,key="الرمز",keycol=GL)
    tl(x,["طالبة","١،","طالبة","٢،","طالبة","٣…"],1455,T(13.72),t,size=70,col=IV)
def s2(x,t):
    colorbg(x,2,t); t0=ls(2); step_badge(x,1,t,t0)
    # key file card
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,470,600,w=600)
    rrect(x,CXC-300,470,600,90,40,(0.85,0.65,0.3,1),1); x.rectangle(CXC-300,520,600,40); rgba((0.85,0.65,0.3,1),1,x); x.fill()
    blit(x,mi(0xe0da,50,NAVY),CXC+230,515,1,1); blit(x,sprite("جدول المفتاح",40,NV,b'Black'),CXC+20,512,1,1)
    for j,n in enumerate(NAMES):
        kk=eo(seg(t,T(19.52)+0.2*j,T(19.52)+0.5+0.2*j)); dy=lerp(-60,0,kk)
        y=620+j*88+dy
        blit(x,sprite(n,36,NV,b'Black'),CXC+150,y,1,kk); blit(x,sprite(f"طالبة {ar(j+1)}",36,(16,60,170),b'Black'),CXC-130,y,1,kk)
        poly(x,[(CXC-260,y+44),(CXC+260,y+44)],(0.9,0.91,0.94,1),kk,fill=False,lw=2,close=False)
    x.restore()
    kl=back(seg(t,T(24.56)-0.1,T(24.56)+0.4))
    if kl>0:
        x.save(); x.translate(CXC+300,470); x.scale(S_(kl),S_(kl)); radial(x,0,0,160,GOLD,0.4); circle(x,0,0,70,LGOLD,1); blit(x,mi(0xe897,76,NAVY),0,0,1,1); x.restore()
    chip(x,CXC,1120,"يبقى عندك فقط",back(seg(t,T(24.56),T(25))),bg=LGOLD,size=34,ic=0xe897)
    tl(x,["ثانيًا:","احفظ","جدول","المفتاح"],1330,t0,t,size=88,col=IV,key="المفتاح",keycol=GL)
    tl(x,["الاسم","+","الرمز","في","ملف","منفصل"],1455,T(19.08),t,size=70,col=IV)
def s3(x,t):
    colorbg(x,3,t); t0=ls(3); step_badge(x,2,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,460,620)
    red=eo(seg(t,T(27.68),T(28.3))); gone=eio(seg(t,T(29.2),T(30.2)))
    if red>0 and gone<1: rrect(x,CXC+130,480,200,580,24,(0.98,0.85,0.85,1),red*(1-gone))
    xc=lerp(CXC,CXC+120,gone); xs=lerp(CXC-240,CXC-120,gone)
    hl=eo(seg(t,T(31.88),T(32.5)))
    if hl>0:
        for cx in (xc,xs): rrect(x,cx-100,480,200,580,24,(1,0.8,0.3,1),hl,fill=False,lw=6)
    table(x,t,510,[("الاسم",[(n,1) for n in NAMES],CXC+230+40*gone,1-gone,NV),
                   ("الرمز",[(f"طالبة {ar(j+1)}",1) for j in range(5)],xc,1,(16,60,170)),
                   ("الدرجة",[(ar(s),1) for s in SCO],xs,1,(60,70,100))])
    if red>0 and gone<1:
        for j in range(5):
            y=590+j*96; s=seg(t,T(28.3)+0.08*j,T(28.7)+0.08*j); poly(x,[(CXC+300,y),(CXC+300-140*s,y)],(0.9,0.25,0.25,1),1-gone,fill=False,lw=6,close=False)
    for j in range(6): poly(x,[(CXC-350,550+j*96),(CXC+350,550+j*96)],(0.9,0.91,0.94,1),1,fill=False,lw=2,close=False)
    x.restore()
    kd=back(seg(t,T(27.68)-0.1,T(27.68)+0.3))*(1-gone)
    if kd>0: x.save(); x.translate(CXC+230,450); x.scale(S_(kd),S_(kd)); circle(x,0,0,46,(0.9,0.25,0.25,1),1); blit(x,mi(0xe872,52,(255,255,254)),0,0,1,1); x.restore()
    tl(x,["ثالثًا:","احذف","عمود","الأسماء"],1330,t0,t,size=88,col=IV,key="احذف",keycol=(14,32,80))
    tl(x,["وأبقِ","الرمز","والدرجات","فقط"],1455,T(31.44),t,size=70,col=IV)
def s4(x,t):
    colorbg(x,4,t); t0=ls(4); step_badge(x,3,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,440,680)
    rrect(x,CXC-380,440,760,90,40,(0.93,0.95,1,1),1); x.rectangle(CXC-380,490,760,40); rgba((0.93,0.95,1,1),1,x); x.fill()
    blit(x,mi(0xe65f,44,(110,80,230)),CXC+320,487,1,1); blit(x,sprite("مساعد الذكاء الاصطناعي",34,NV,b'Black'),CXC+80,485,1,1)
    # prompt bubble (typed)
    pr=seg(t,T(35.6),T(38.6))
    if pr>0:
        rrect(x,CXC-330,560,660,150,30,(0.16,0.36,0.85,1),1)
        l1=sprite("حلّل النتائج حسب المهارة،",32,(255,255,254),b'Bold'); l2=sprite("وصنّف الطالبات في ٣ مجموعات",32,(255,255,254),b'Bold')
        for sp,yy,p0,p1 in ((l1,610,0,0.5),(l2,665,0.5,1)):
            q=cl((pr-p0)/(p1-p0))
            if q>0:
                x.save(); w=sp['adv']; x.rectangle(CXC+300-w*q,yy-30,w*q+4,60); x.clip(); blit(x,sp,CXC+300-w/2,yy,1,1); x.restore()
    G3=[("متقدّمة","طالبة ١ • طالبة ٤",(0.15,0.62,0.42,1)),("متوسطة","طالبة ٢ • طالبة ٥",(0.16,0.36,0.85,1)),("تحتاج دعمًا","طالبة ٣",(0.95,0.5,0.15,1))]
    for j,(g,m,c) in enumerate(G3):
        kk=back(seg(t,T(38.96)+0.35*j,T(38.96)+0.5+0.35*j))
        if kk<=0: continue
        y=790+j*100; x.save(); x.translate(CXC,y); x.scale(S_(kk),S_(kk))
        rrect(x,-330,-40,660,80,24,(0.96,0.97,0.99,1),1); rrect(x,130,-30,190,60,30,c,1)
        blit(x,sprite(g,30,(255,255,254),b'Black'),225,-3,1,1); blit(x,sprite(m,32,NV,b'Bold'),-100,-3,1,1); x.restore()
    x.restore()
    tl(x,["رابعًا:","اكتب","طلبك"],1330,t0,t,size=88,col=IV,key="طلبك",keycol=GL)
    tl(x,["حسب","المهارة","•","٣","مجموعات"],1455,T(36.6),t,size=70,col=IV)
def s5(x,t):
    colorbg(x,5,t); t0=ls(5); step_badge(x,4,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    # formula bar
    kf=eo(seg(t,T(48.16)-0.2,T(48.16)+0.3))
    rrect(x,CXC-380,430,760,80,20,(1,1,1,1),0.97*max(kf,0.0001) if kf>0 else 0)
    if kf>0:
        rrect(x,CXC-380,430,90,80,20,(0.15,0.55,0.3,1),kf); blit(x,sprite("fx",34,(255,255,254),b'Black',rtl=False),CXC-335,468,1,kf)
        f=sprite("=XLOOKUP(B2, Key!B:B, Key!A:A)",30,(30,40,70),b'Bold',rtl=False); q=seg(t,T(48.16),T(49.9))
        x.save(); x.rectangle(CXC-280,440,f['adv']*q+4,60); x.clip(); blit(x,f,CXC-280+f['adv']/2,470,1,kf); x.restore()
    panel(x,540,560)
    GR=["متقدّمة","متوسطة","تحتاج دعمًا","متقدّمة","متوسطة"]; GC=[(30,140,90),(16,60,170),(220,110,20),(30,140,90),(16,60,170)]
    blit(x,sprite("الرمز",28,(110,120,150),b'Black'),CXC+230,580,1,1); blit(x,sprite("المجموعة",28,(110,120,150),b'Black'),CXC,580,1,1); blit(x,sprite("الاسم",28,(110,120,150),b'Black'),CXC-230,580,1,1)
    hl=eo(seg(t,T(50.64)-0.3,T(50.64)))
    if hl>0: rrect(x,CXC-330,600,200,480,20,(1,0.93,0.7,1),hl)
    for j in range(5):
        y=650+j*88
        blit(x,sprite(f"طالبة {ar(j+1)}",32,(16,60,170),b'Black'),CXC+230,y,1,1)
        blit(x,sprite(GR[j],32,GC[j],b'Black'),CXC,y,1,1)
        tm=T(50.64)+0.3*j; kk=back(seg(t,tm,tm+0.35))
        if kk>0: blit(x,sprite(NAMES[j],34,NV,b'Black'),CXC-230,y-30*(1-kk),1,cl(kk))
        poly(x,[(CXC-350,y+44),(CXC+350,y+44)],(0.9,0.91,0.94,1),1,fill=False,lw=2,close=False)
    x.restore()
    chip(x,CXC+230,1130,"جدول المفتاح",back(seg(t,T(45.6),T(46.1))),bg=LGOLD,size=30,ic=0xe0da)
    tl(x,["خامسًا:","أعد","الأسماء"],1330,t0,t,size=88,col=IV,key="أعد",keycol=GL)
    tl(x,["دالة","البحث","في","إكسل","بالرمز"],1455,T(48.16),t,size=70,col=IV,key="إكسل",keycol=(14,32,80))
def s6(x,t):
    sky(x,t,warm=0.3); t0=ls(6); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,720,300,k,t,12)
    kb=back(seg(t,t0-0.2,t0+0.5))
    if kb>0:
        x.save(); x.translate(540,720); x.scale(S_(kb),S_(kb)); radial(x,0,0,380,GOLD,0.4)
        circle(x,0,0,170,LGOLD,1); blit(x,mi(0xe897,180,NAVY),0,0,1,1); x.restore()
        kc=back(seg(t,T(56.16)-0.1,T(56.16)+0.4))
        if kc>0: x.save(); x.translate(680,600); x.scale(S_(kc),S_(kc)); circle(x,0,0,60,(0.15,0.68,0.45,1),1); blit(x,mi(0xe5ca,72,(255,255,254)),0,0,1,1); x.restore()
    qa=T(58.92); out=eio(seg(t,qa-0.3,qa))
    tl(x,["تحليل","دقيق…"],1180,T(55.68),t,size=96,col=GL,out=out,cx=540)
    tl(x,["وخصوصية","محفوظة"],1300,T(56.96),t,size=84,col=IV,out=out,cx=540)
    if t>qa-0.2: bubble_q(x,t,qa,["هل","جرّبت","هذه","الطريقة"],["من","قبل؟"],T(60.08),T(61.68),"الطريقة")

SCENES=[s0,s1,s2,s3,s4,s5,s6]
TR=0.75
def draw(x,t):
    si=sum(1 for b in SC[1:] if t>=b); b=SC[si] if si>0 else -9
    if not(si>0 and t<b+TR):
        SCENES[si](x,t); return
    e=(t-b)/TR; E=eio(e); kind=KINDS[si]
    x.push_group(); SCENES[si-1](x,t); A=x.pop_group(); x.push_group(); SCENES[si](x,t); Bp=x.pop_group()
    if kind=='burst':
        cx,cy=540,720; Rr=lerp(0,2300,E); x.set_source(A); x.paint()
        x.save(); x.new_path(); x.arc(cx,cy,max(Rr,0.1),0,2*math.pi); x.clip(); x.set_source(Bp); x.paint(); x.restore()
        circle(x,cx,cy,Rr,(1,0.85,0.45,1),1-E,fill=False,lw=24)
    elif kind=='diag':
        x.set_source(A); x.paint(); d=lerp(-700,W+H,E); sg=1 if si%2 else -1
        x.save()
        if sg<0: x.translate(W,0); x.scale(-1,1)
        x.new_path(); x.move_to(d,0); x.line_to(d-H*0.6,H); x.line_to(-H,H); x.line_to(-H,0); x.close_path(); x.clip()
        if sg<0: x.scale(-1,1); x.translate(-W,0)
        x.set_source(Bp); x.paint(); x.restore()
        x.save()
        if sg<0: x.translate(W,0); x.scale(-1,1)
        poly(x,[(d,0),(d+70,0),(d+70-H*0.6,H),(d-H*0.6,H)],(1,0.82,0.3,1),1); x.restore()
    elif kind=='push':
        x.save(); x.translate(0,-H*E); x.set_source(A); x.paint(); x.restore()
        x.save(); x.translate(0,H*(1-E)); x.set_source(Bp); x.paint(); x.restore()
        if 0<E<1: rrect(x,0,H*(1-E)-14,W,28,0,(1,0.85,0.4,1),1)
    elif kind=='zoom':
        x.save(); x.translate(540,960); s=lerp(1,2.4,E); x.scale(s,s); x.translate(-540,-960); x.set_source(A); x.paint(); x.restore()
        x.save(); x.translate(540,960); s=lerp(1.35,1,eo(e)); x.scale(s,s); x.translate(-540,-960); x.set_source(Bp); x.paint_with_alpha(eo(e)); x.restore()
    else:
        x.set_source(Bp); x.paint()
        for sg in (-1,1):
            x.save(); x.new_path(); x.rectangle(0 if sg<0 else W/2,0,W/2,H); x.clip(); x.translate(sg*W/2*E,0); x.set_source(A); x.paint(); x.restore()
        for sg in (-1,1): poly(x,[(W/2+sg*W/2*E,0),(W/2+sg*W/2*E,H)],(1,0.85,0.4,1),1-E,fill=False,lw=16,close=False)
def frame(fi):
    t=fi/FPS; R.FT[0]=t
    surf=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); x=cairo.Context(surf); x.set_antialias(cairo.ANTIALIAS_BEST)
    fin=eio(seg(t,OUTRO-0.4,OUTRO+0.2))
    if fin<1:
        x.push_group(); draw(x,t); side_cmds(x,t); x.pop_group_to_source(); x.paint()
    if fin>0:
        x.push_group(); R.background(x,t); x.pop_group_to_source(); x.paint_with_alpha(fin)
    top_logo(x,t); bottom_handle(x,t); R.outro(x,t)
    fade=eo(seg(t,0,0.35))*(1-eio(seg(t,DUR-0.6,DUR)))
    if fade<1: fc=G['bgc']; x.set_source_rgba(fc[0],fc[1],fc[2],1-fade); x.paint()
    surf.flush(); a=np.ndarray((H,W,4),np.uint8,surf.get_data()); return a[...,[2,1,0]].tobytes()
if __name__=='__main__':
    out=sys.argv[1]
    if len(sys.argv)>2:
        init()
        for tt in sys.argv[2].split(','): Image.frombytes('RGB',(W,H),frame(int(float(tt)*FPS))).save(f"{out}_{tt}.png")
        sys.exit()
    print('DUR',DUR,flush=True)
    p=subprocess.Popen(['ffmpeg','-y','-loglevel','error','-f','rawvideo','-pix_fmt','rgb24','-s',f'{W}x{H}','-r',str(FPS),'-i','-','-c:v','libx264','-preset','slow','-crf','19','-pix_fmt','yuv420p',out],stdin=subprocess.PIPE)
    with Pool(3,initializer=init,maxtasksperchild=60) as pool:
        for b in pool.imap(frame,range(NF),chunksize=4): p.stdin.write(b)
    p.stdin.close(); p.wait()
DINGS=[(3.84,1568),(8.92,1760),(13.72,1319),(19.52,1568),(24.56,1175),(27.68,1319),(38.96,1760),(48.16,1568),(50.64,1976),(56.16,1760),(60.08,1976)]
