# Reel v27: Muse in WhatsApp — full-bleed story style (framed night opener, coloured scenes, bold transitions, single closing scene)
import sys,os,math,subprocess,numpy as np,cairo
HERE=os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0,HERE+'/../v26code'); sys.path.insert(0,HERE+'/../v27code')
import reel26 as N
from reel26 import (R,B,W,H,FPS,cl,seg,eo,eio,back,lerp,circle,rrect,poly,radial,sprite,blit,mi,pop_ring,LBLUE,LGOLD,GOLD,
                    S_,G,sparkles,NAVY,BLUEC,text_line,top_logo,bottom_handle,init,sky,IV,GL)
from render import (fluffy,hidden_list,wa_phone,wa_wall,wa_header,wa_input,wa_bubble,ticks,hand,ripple,result,CMDS,ring,ban,
                    icon_disc,WA_TXT,WA_GRAY)
CMDS=[('أخفِ الأسماء',0xe897),('حلّل حسب المهارة',0xe26b),('ابحث عن الفجوة',0xe8b6),('حوّل الرقم إلى قرار',0xe065)]
from PIL import Image
from render import rgba
from multiprocessing import Pool
TEMPO=1.0; OFF=1.4; VOICE_LEN=57.44
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.6; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B,N): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=740
CXC=600
L=[(0,6.16),(6.28,11.72),(12.16,19.76),(19.8,25.92),(26.12,32.4),(32.56,39.68),(39.76,47.2),(47.32,52.08),(52.96,57.44)]
def ls(i): return T(L[i][0])
def le(i): return T(L[i][1])
SC=[0,ls(2)-0.3,ls(3)-0.25,ls(4)-0.25,ls(5)-0.25,ls(6)-0.25,ls(7)-0.3]
KINDS=[None,'burst','diag','push','zoom','diag','doors']
PAL={1:((0.03,0.42,0.46),(0.05,0.62,0.6)),2:((0.22,0.10,0.42),(0.42,0.18,0.55)),3:((0.86,0.36,0.34),(0.98,0.58,0.42)),
     4:((0.10,0.32,0.78),(0.30,0.62,0.98)),5:((0.06,0.48,0.30),(0.20,0.70,0.45)),6:((0.92,0.48,0.10),(1.0,0.70,0.30)),7:((0.45,0.10,0.32),(0.72,0.22,0.42))}
def colorbg(x,i,t):
    N.BGS[i]=PAL[i]; N.colorbg(x,i,t)
def tl(x,words,y,t0,t,**k): text_line(x,words,y,t0-0.08,t,cx=k.pop('cx',CXC),**k)
def side_cmds(x,t):
    a=eo(seg(t,SC[1]-0.3,SC[1]+0.3))*(1-eio(seg(t,SC[6]+0.1,SC[6]+0.6)))
    if a<=0: return
    ys=[560,800,1040,1280]
    poly(x,[(112,ys[0]),(112,ys[-1])],(1,0.9,0.6,1),0.35*a,fill=False,lw=3,close=False)
    for i,y in enumerate(ys):
        on=t>=SC[1+i]; k=seg(t,SC[1+i],SC[1+i]+0.6)
        r=lerp(30,40,eo(k)) if on else 28
        circle(x,112,y,r,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,mi(CMDS[i][1],int(r*1.1),(14,32,80) if on else (60,70,110)),112,y,1,a)
        if on: pop_ring(x,112,y,56,k,a)
# ---------- scenes ----------
NV=(14,32,80); INKF=(0.06,0.13,0.31,1)
def panel(x,y0,h,a=1,w=760):
    rrect(x,CXC-w/2+6,y0+10,w,h,40,(0,0,0,1),0.15*a); rrect(x,CXC-w/2,y0,w,h,40,(1,1,1,1),0.97*a)
SK=[("الفهم",85),("التطبيق",70),("التحليل",45),("التقويم",62)]
def bars(x,t,t0,y0=470,hl=None,gap=0,a=1):
    panel(x,y0,600,a)
    base=y0+500; Hm=380
    for j in range(5): poly(x,[(CXC-330,base-j*Hm/4),(CXC+330,base-j*Hm/4)],(0.88,0.9,0.94,1),a,fill=False,lw=2,close=False)
    for j,(nm,v) in enumerate(SK):
        cx=CXC+240-j*160; g=eo(seg(t,t0+0.25*j,t0+0.9+0.25*j)); h=Hm*v/100*g
        col=(0.16,0.36,0.85,1)
        if hl is not None and j==hl: col=lerp((0.16,0.36,0.85),(0.95,0.42,0.30),gap)+(1,) if False else tuple(lerp(c0,c1,gap) for c0,c1 in zip((0.16,0.36,0.85),(0.95,0.42,0.30)))+(1,)
        if hl is not None and j==hl and gap>0: radial(x,cx,base-h/2,170,(0.98,0.55,0.35),0.4*gap*a)
        rrect(x,cx-50,base-h,100,max(h,1),18,col,a)
        if g>0.05: blit(x,sprite(f"{v}٪".translate(str.maketrans('0123456789','٠١٢٣٤٥٦٧٨٩')),34,NV,b'Black'),cx,base-h-30,1,a*g)
        blit(x,sprite(nm,30,(60,70,100),b'Bold'),cx,base+42,1,a)
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.5,1.4)); out1=eio(seg(t,ls(1)-0.5,ls(1)))
    if k>0 and out1<1:   # scrolling score sheet (fictional, no names)
        a=1-out1; x.save(); x.translate(540,740); x.scale(S_(k),S_(k)); x.translate(-540,-740)
        rrect(x,250,470,580,560,36,(1,1,1,1),0.96*a)
        x.save(); x.rectangle(250,540,580,470); x.clip()
        rng=np.random.default_rng(4); off=(t*90)%62
        for j in range(12):
            y=560+j*62-off; rrect(x,300,y,220,22,11,(0.85,0.87,0.92,1),a)
            v=int(rng.uniform(40,98)); blit(x,sprite(str(v).translate(str.maketrans('0123456789','٠١٢٣٤٥٦٧٨٩')),34,NV,b'Black'),700,y+10,1,a)
            poly(x,[(280,y+40),(800,y+40)],(0.9,0.91,0.94,1),a,fill=False,lw=2,close=False)
        x.restore()
        rrect(x,250,470,580,64,32,(0.16,0.36,0.85,1),a); blit(x,sprite("نتائج الاختبار",32,(255,255,254),b'Black'),540,500,1,a)
        kq=back(seg(t,T(3.6)-0.1,T(3.6)+0.4))
        if kq>0: x.save(); x.translate(780,500); x.scale(S_(kq),S_(kq)); circle(x,0,0,62,LGOLD,a); blit(x,sprite("؟",80,NAVY,b'Black'),0,-8,1,a); x.restore()
        x.restore()
    if t>ls(1)-0.5:   # floating digits converge into a lightbulb (decision)
        e=eio(seg(t,T(8.92),T(9.9))); rng=np.random.default_rng(9)
        for j in range(18):
            sx=rng.uniform(220,860); sy=rng.uniform(420,1000); ex=540+60*math.cos(j); ey=720+60*math.sin(j)
            al=eo(seg(t,ls(1)-0.4+0.03*j,ls(1)+0.1+0.03*j))*(1-e)
            if al>0: blit(x,sprite(str(int(rng.uniform(10,99))).translate(str.maketrans('0123456789','٠١٢٣٤٥٦٧٨٩')),int(rng.uniform(40,80)),(200,210,240),b'Black'),lerp(sx,ex,e)+8*math.sin(t*2+j),lerp(sy,ey,e),1,al*0.8)
        kb=back(seg(t,T(9.6),T(10.2)))
        if kb>0:
            sparkles(x,540,720,260,kb,t,10); x.save(); x.translate(540,720); x.scale(S_(kb),S_(kb)); radial(x,0,0,330,GOLD,0.4)
            circle(x,0,0,150,LGOLD,1); blit(x,mi(0xe0f0,170,NAVY),0,0,1,1); x.restore()
            kc=back(seg(t,T(10.8)-0.1,T(10.8)+0.4))
            if kc>0: x.save(); x.translate(540,930); x.scale(S_(kc),S_(kc)); rrect(x,-110,-38,220,76,38,(1,1,1,1),1); blit(x,sprite("القرار",40,NAVY,b'Black'),0,-3,1,1); x.restore()
    out=eio(seg(t,ls(1)-0.3,ls(1)))
    tl(x,["نتائج","الاختبار","بين","يديك…"],1150,ls(0),t,size=74,col=IV,key="الاختبار",keycol=GL,out=out,cx=540)
    tl(x,["هل","تعرف","ماذا","تقول","لك؟"],1280,T(3.6),t,size=96,col=GL,out=out,cx=540)
    if t>ls(1)-0.3:
        tl(x,["الأرقام","وحدها","لا","تكفي…"],1150,ls(1),t,size=78,col=IV,key="لا\u00a0تكفي…" if False else "تكفي…",keycol=GL,cx=540)
        tl(x,["التحليل","يصنع","القرار"],1280,T(8.92),t,size=100,col=GL,key="القرار",keycol=IV,cx=540)
def step_badge(x,i,t,t0):
    kn=back(seg(t,t0-0.1,t0+0.35))
    if kn>0:
        x.save(); x.translate(CXC-300,330); x.scale(S_(kn),S_(kn)); circle(x,0,0,62,LGOLD,1); blit(x,sprite("١٢٣٤"[i],70,NAVY,b'Black'),0,-4,1,1); x.restore()
def s1(x,t):
    colorbg(x,1,t); t0=ls(2); step_badge(x,0,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,470,640)
    blit(x,sprite("الاسم",30,(110,120,150),b'Bold'),CXC+230,520,1,1); blit(x,sprite("الدرجة",30,(110,120,150),b'Bold'),CXC-250,520,1,1)
    rng=np.random.default_rng(5)
    for j in range(5):
        y=590+j*96; poly(x,[(CXC-340,y-36),(CXC+340,y-36)],(0.9,0.91,0.94,1),1,fill=False,lw=2,close=False)
        tm=T(14.64)+j*0.45 if j<2 else T(16.4)+0.35*(j-1)
        m=eio(seg(t,tm,tm+0.4))
        # name placeholder (blurred bar) -> "طالبة n"
        if m<1: rrect(x,CXC+100,y-14,260,28,14,(0.80,0.82,0.88,1),1-m)
        if m>0: blit(x,sprite(f"طالبة {'١٢٣٤٥'[j]}",36,NV,b'Black'),CXC+230,y,1,m)
        v=int(rng.uniform(45,96)); blit(x,sprite(str(v).translate(str.maketrans('0123456789','٠١٢٣٤٥٦٧٨٩')),36,(60,70,100),b'Bold'),CXC-250,y,1,1)
    x.restore()
    kl=back(seg(t,T(17.56)-0.1,T(17.56)+0.4))
    if kl>0:
        x.save(); x.translate(CXC+300,470); x.scale(S_(kl),S_(kl)); radial(x,0,0,160,GOLD,0.4); circle(x,0,0,70,LGOLD,1); blit(x,mi(0xe897,76,NAVY),0,0,1,1); x.restore()
        pop_ring(x,CXC+300,470,90,seg(t,T(17.56),T(17.56)+0.6),1)
    tl(x,["أولًا:","أخفِ","الأسماء"],1330,t0,t,size=90,col=IV,key="أولًا:",keycol=GL)
    tl(x,["فالخصوصية","أولًا"],1455,T(17.56),t,size=76,col=IV,key="فالخصوصية",keycol=(14,32,80))
def s2(x,t):
    colorbg(x,2,t); t0=ls(3); step_badge(x,1,t,t0)
    bars(x,t,T(20.92))
    kc=back(seg(t,T(23.52)-0.1,T(23.52)+0.4))
    if kc>0:
        x.save(); x.translate(CXC+150,410); x.scale(S_(kc),S_(kc)); rrect(x,-190,-40,380,80,40,(1,1,1,1),1)
        blit(x,sprite("الدرجة الكلية ٦٥٪",32,(110,120,150),b'Black'),0,-3,1,1)
        s=seg(t,T(24.12),T(24.6)); poly(x,[(-170,0),(-170+340*s,0)],(0.92,0.3,0.3,1),1,fill=False,lw=7,close=False); x.restore()
    tl(x,["ثانيًا:","حلّل","حسب","المهارة"],1330,t0,t,size=90,col=IV,key="المهارة",keycol=GL)
    tl(x,["لا","حسب","الدرجة","الكلية"],1455,T(23.52),t,size=72,col=IV)
def s3(x,t):
    colorbg(x,3,t); t0=ls(4); step_badge(x,2,t,t0)
    g=eio(seg(t,T(27.84),T(28.6)))
    bars(x,t,-99,hl=2,gap=g)
    # magnifier travels to the weakest bar
    km=eo(seg(t,t0,t0+0.4)); e=eio(seg(t,t0+0.2,T(27.84)))
    if km>0:
        base=970; cx=lerp(CXC+240,CXC-80,e); cy=base-380*0.45-20+40*math.sin(t*2)*(1-e)
        x.save(); x.translate(cx,cy); x.scale(km,km)
        circle(x,0,0,92,(1,1,1,1),0.18); circle(x,0,0,92,NAVY if False else INKF,1,fill=False,lw=14)
        x.save(); x.rotate(0.8); rrect(x,88,-16,120,32,16,INKF,1); x.restore(); x.restore()
    kg=back(seg(t,T(28.76)-0.1,T(28.76)+0.4))
    if kg>0: x.save(); x.translate(CXC-80,420); x.scale(S_(kg),S_(kg)); rrect(x,-120,-40,240,80,40,(0.95,0.42,0.30,1),1); blit(x,sprite("الفجوة",40,(255,255,254),b'Black'),0,-3,1,1); x.restore()
    tl(x,["ثالثًا:","ابحث","عن","الفجوة"],1330,t0,t,size=90,col=IV,key="الفجوة",keycol=(14,32,80))
    tl(x,["أضعف","مهارة","=","بداية","خطتك"],1455,T(28.76),t,size=72,col=IV)
def s4(x,t):
    colorbg(x,4,t); t0=ls(5); step_badge(x,3,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,450,660)
    # number -> decision
    rrect(x,CXC+110,490,220,110,30,(0.98,0.92,0.9,1),1); blit(x,sprite("التحليل ٤٥٪",32,(200,70,50),b'Black'),CXC+220,545,1,1)
    ea=eo(seg(t,T(34.4),T(34.9))); poly(x,[(CXC+90,545),(CXC+90-160*ea,545)],(0.16,0.36,0.85,1),1,fill=False,lw=8,close=False)
    if ea>0.95: poly(x,[(CXC-70,545),(CXC-50,527),(CXC-50,563)],(0.16,0.36,0.85,1),1)
    kd=back(seg(t,T(34.72),T(35.2)))
    if kd>0: x.save(); x.translate(CXC-200,545); x.scale(S_(kd),S_(kd)); rrect(x,-120,-55,240,110,30,(0.16,0.36,0.85,1),1); blit(x,sprite("قرار",44,(255,255,254),b'Black'),0,-3,1,1); x.restore()
    for j,st in enumerate(["نشاط علاجي قصير","تعلّم في مجموعات","اختبار قصير للقياس"]):
        y=680+j*130; kk=eo(seg(t,T(35.68)+0.5*j,T(35.68)+0.4+0.5*j)); 
        if kk<=0: continue
        rrect(x,CXC-330,y,660,100,26,(0.93,0.96,1,1),kk); blit(x,sprite(f"{'١٢٣'[j]}. {st}",36,NV,b'Black'),CXC+60,y+50,1,kk)
        done=seg(t,T(38)+0.35*j,T(38)+0.3+0.35*j)
        circle(x,CXC+270,y+50,30,(0.15,0.68,0.45,1) if done>0 else (0.8,0.82,0.86,1),kk)
        if done>0: blit(x,mi(0xe5ca,40,(255,255,254)),CXC+270,y+50,back(done),1)
    x.restore()
    tl(x,["رابعًا:","حوّل","الرقم","إلى","قرار"],1330,t0,t,size=88,col=IV,key="قرار",keycol=GL)
    tl(x,["خطة","علاجية","في","٣","خطوات"],1455,T(35.68),t,size=72,col=IV)
AX=["الإنجاز الدراسي","النمو الشخصي","التدريس والتقويم","مناخ المدرسة وبيئة التعلّم","القيادة والإدارة والحوكمة"]
def s5(x,t):
    colorbg(x,5,t); t0=ls(6)
    sp=eio(seg(t,T(43.76),T(44.4)))
    k=back(seg(t,t0,t0+0.5))
    if sp<1:   # clipboard form
        a=1-sp; x.save(); x.translate(CXC,780); x.scale(S_(k)*(1-0.3*sp),S_(k)*(1-0.3*sp)); x.translate(-CXC,-780)
        panel(x,420,720,a); rrect(x,CXC-90,400,180,50,20,(0.85,0.65,0.3,1),a)
        blit(x,sprite("استمارة تطوير الأداء المدرسي",34,NV,b'Black'),CXC,490,1,a)
        for j,ax in enumerate(AX):
            y=545+j*112; kk=eo(seg(t,T(41.08)+0.2*j,T(41.08)+0.4+0.2*j))
            rrect(x,CXC-340,y,680,96,24,(0.94,0.96,0.98,1),a*kk)
            circle(x,CXC+295,y+48,26,(0.16,0.36,0.85,1),a*kk); blit(x,sprite('١٢٣٤٥'[j],30,(255,255,254),b'Black'),CXC+295,y+46,1,a*kk)
            sp_=sprite(ax,30,(40,50,80),b'Bold'); blit(x,sp_,CXC+250-sp_['adv']/2,y+48,1,a*kk)
            for d in range(3): circle(x,CXC-300+d*44,y+48,13,(0.16,0.36,0.85,1) if d< (3,2,3,2,1)[j] else (0.84,0.86,0.9,1),a*kk)
        x.restore()
    if sp>0:
        for j,(lab,col,ic,items,wt) in enumerate(((" نقاط القوة",(0.15,0.62,0.42,1),0xe8dc,["الإنجاز الدراسي","التدريس والتقويم"],T(44.28)),
                                                   ("فرص التحسين",(0.95,0.55,0.15,1),0xe8e5,["مناخ المدرسة وبيئة التعلّم","القيادة والإدارة والحوكمة"],T(45.56)))):
            kk=back(seg(t,wt-0.3,wt+0.2))
            if kk<=0: continue
            cy=640+j*300; x.save(); x.translate(CXC,cy); x.scale(S_(kk),S_(kk))
            rrect(x,-370,-120,740,250,36,(1,1,1,1),0.97); rrect(x,-370,-120,740,80,36,col,1); x.rectangle(-370,-70,740,30); rgba(col,1,x); x.fill()
            blit(x,mi(ic,48,(255,255,254)),300,-80,1,1); blit(x,sprite(lab.strip(),40,(255,255,254),b'Black'),110,-82,1,1)
            for q,it in enumerate(items): blit(x,sprite("• "+it,32,(40,50,80),b'Bold'),120,-5+q*60,1,1)
            x.restore()
    tl(x,["استمارة","تطوير","الأداء","المدرسي"],1330,T(41.08),t,size=82,col=IV,key="الأداء",keycol=GL)
    tl(x,["نقاط","القوة","+","فرص","التحسين"],1455,T(43.76),t,size=72,col=IV)
def s6(x,t):
    sky(x,t,warm=0.3); t0=ls(7); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,720,320,k,t,12)
    base=1000; Hm=420
    for j in range(4):
        cx=540+240-j*160; g=eo(seg(t,t0+0.2*j,t0+1.2+0.2*j)); v=lerp(SK[j][1],92+2*j,eio(seg(t,T(49.2),T(51.5))))
        h=Hm*v/100*g; rrect(x,cx-52,base-h,104,max(1,h),20,LGOLD if j%2==0 else (0.55,0.72,1,1),1)
        blit(x,mi(CMDS[j][1],50,NV),cx,base-h+50,1,g) if h>100 else None
    poly(x,[(240,base+4),(840,base+4)],(1,0.95,0.85,1),0.6*k,fill=False,lw=4,close=False)
    qa=T(52.96); out=eio(seg(t,qa-0.3,qa))
    tl(x,["الأرقام","تتكلم…"],1180,t0,t,size=100,col=GL,out=out,cx=540)
    tl(x,["عندما","نُحسن","الإصغاء","إليها"],1300,T(49.2),t,size=72,col=IV,out=out,cx=540)
    if t>qa-0.2:
        kq=back(seg(t,qa-0.1,qa+0.4),1.3)
        if kq>0:
            x.save(); x.translate(540,1240); x.scale(S_(kq),S_(kq))
            rrect(x,-420,-110,840,220,50,(1,1,1,1),0.96); poly(x,[(-220,106),(-260,170),(-150,106)],(1,1,1,1),0.96); x.restore()
            tl(x,["ما","أول","مهارة"],1190,T(54.16),t,size=70,col=NAVY,key="مهارة",keycol=BLUEC,cx=540)
            tl(x,["ستعالجها","في","مدرستك؟"],1290,T(55.52),t,size=70,col=NAVY,cx=540)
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
