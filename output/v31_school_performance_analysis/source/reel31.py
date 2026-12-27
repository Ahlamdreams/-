# Reel v27: Muse in WhatsApp — full-bleed story style (framed night opener, coloured scenes, bold transitions, single closing scene)
import sys,os,math,subprocess,numpy as np,cairo
HERE=os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0,HERE+'/../v26code'); sys.path.insert(0,HERE+'/../v27code')
import reel26 as N
from reel26 import (R,B,W,H,FPS,cl,seg,eo,eio,back,lerp,circle,rrect,poly,radial,sprite,blit,mi,pop_ring,LBLUE,LGOLD,GOLD,
                    S_,G,sparkles,NAVY,BLUEC,text_line,top_logo,bottom_handle,init,sky,IV,GL)
from render import (fluffy,hidden_list,wa_phone,wa_wall,wa_header,wa_input,wa_bubble,ticks,hand,ripple,result,CMDS,ring,ban,
                    icon_disc,WA_TXT,WA_GRAY)
CMDS=[('اجمع الأدلة',0xe2c7),('قدّر المؤشرات',0xe838),('ارسم المخطط',0xe26b),('حدّد الأولويات',0xe153),('خطة التطوير',0xe85d)]
from PIL import Image
from render import rgba
from multiprocessing import Pool
TEMPO=1.08; OFF=1.4; VOICE_LEN=67.48
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.6; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B,N): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=740
CXC=600
L=[(0, 6.96), (7.08, 20.56), (21.28, 30.4), (30.44, 37.44), (37.64, 44.08), (44.24, 52.4), (52.56, 61.68), (61.76, 68.32), (68.36, 72.88)]
def ls(i): return T(L[i][0])
def le(i): return T(L[i][1])
SC=[0,ls(1)-0.3,ls(2)-0.25,ls(3)-0.25,ls(4)-0.25,ls(5)-0.25,ls(6)-0.25,ls(7)-0.3]
KINDS=[None,'burst','diag','push','zoom','diag','push','doors']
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
SIDE=(2,7)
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
DOM=[("الإنجاز الدراسي",0xe80c),("النمو الشخصي",0xe87d),("التدريس والتقويم",0xe85d),("مناخ المدرسة وبيئة التعلّم",0xe545),("القيادة والإدارة والحوكمة",0xe84f)]
SHORT=["الإنجاز الدراسي","النمو الشخصي","التدريس والتقويم","مناخ المدرسة","القيادة والحوكمة"]
VAL=[68,78,84,74,82]
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.5,1.4))
    if k>0:
        x.save(); x.translate(540,720); x.scale(S_(k),S_(k)); radial(x,0,0,380,GOLD,0.25)
        rrect(x,-200,-250,400,500,34,(1,1,1,1),0.96); rrect(x,-80,-275,160,56,22,(0.85,0.65,0.3,1),1)
        for j in range(5):
            y=-160+j*80; circle(x,150,y,18,(0.16,0.36,0.85,1),1); rrect(x,-30,y-12,150,24,12,(0.82,0.85,0.92,1),1)
            for d in range(3): circle(x,-150+d*40,y,10,(0.16,0.36,0.85,1) if (j+d)%3 else (0.84,0.86,0.9,1),1)
        kq=back(seg(t,T(3.08)-0.1,T(3.08)+0.4))
        if kq>0: x.save(); x.translate(190,-230); x.scale(S_(kq),S_(kq)); circle(x,0,0,72,LGOLD,1); blit(x,sprite("؟",96,NAVY,b'Black'),0,-10,1,1); x.restore()
        x.restore()
    tl(x,["استمارة","تطوير","الأداء","المدرسي…"],1150,ls(0),t,size=74,col=IV,key="الأداء",keycol=GL,cx=540)
    tl(x,["كيف","تحلّلها","لخطة","حقيقية؟"],1280,T(3.08),t,size=94,col=GL,key="حقيقية؟",keycol=IV,cx=540)
def s1(x,t):
    colorbg(x,1,t)
    ws=[9.36,11.04,12.68,14.56,17.64]
    for j,(nm,ic) in enumerate(DOM):
        kk=back(seg(t,T(ws[j])-0.15,T(ws[j])+0.35))
        if kk<=0: continue
        y=480+j*128; x.save(); x.translate(540,y); x.scale(S_(kk),S_(kk))
        rrect(x,-390,-52,780,104,30,(1,1,1,1),0.97)
        circle(x,330,0,34,LGOLD,1); blit(x,sprite(ar(j+1),36,NAVY,b'Black'),330,-3,1,1)
        circle(x,250,0,32,(0.9,0.94,1,1),1); blit(x,mi(ic,40,BLUEC),250,0,1,1)
        sp=sprite(nm,36,NV,b'Black'); blit(x,sp,200-sp['adv']/2,-3,1,1); x.restore()
    tl(x,["ابدأ","بالمجالات","الخمسة"],1330,ls(1),t,size=92,col=IV,key="الخمسة",keycol=GL,cx=540)
    kq=eo(seg(t,T(9.36),T(9.9)))
    blit(x,sprite("إطار تقويم أداء المدارس",34,(255,255,254),b'Bold'),540,1440,1,0.85*kq)
def s2(x,t):
    colorbg(x,2,t); t0=ls(2); step_badge(x,0,t,t0)
    kf=back(seg(t,t0,t0+0.5))
    if kf>0:   # folder
        x.save(); x.translate(CXC,920); x.scale(S_(kf),S_(kf)); radial(x,0,0,300,GOLD,0.3)
        rrect(x,-200,-120,160,60,20,(0.95,0.72,0.3,1),1); rrect(x,-200,-90,400,230,30,(0.98,0.78,0.35,1),1)
        blit(x,sprite("أدلّة المجال",36,NAVY,b'Black'),0,25,1,1); x.restore()
    EV=[("نتائج",0xe26b,24.96),("زيارات صفّية",0xe86e,26.04),("استبانات",0xe801,27.68)]
    for j,(nm,ic,w) in enumerate(EV):
        ka=back(seg(t,T(w)-0.15,T(w)+0.3)); fl=eio(seg(t,T(28.2)+0.12*j,T(28.8)+0.12*j))
        if ka<=0: continue
        sx=CXC+220-j*220; sy=560
        cx=lerp(sx,CXC,fl); cy=lerp(sy,900,fl); sc=S_(ka)*(1-0.6*fl)
        if fl>=1: continue
        x.save(); x.translate(cx,cy); x.scale(sc,sc); circle(x,0,0,80,(1,1,1,1),0.97); blit(x,mi(ic,74,BLUEC),0,-10,1,1)
        blit(x,sprite(nm,23,NV,b'Black'),0,52,1,1); x.restore()
    kb=back(seg(t,T(28.84)-0.1,T(28.84)+0.4))
    chip(x,CXC,1130,"بدون أسماء",kb,bg=(1,1,1,1),fg=(200,60,50),size=36,ic=0xe8f5)
    tl(x,["أولًا:","اجمع","أدلّة","لكل","مجال"],1330,t0,t,size=86,col=IV,key="أدلّة",keycol=GL)
    tl(x,["نتائج","•","زيارات","صفية","•","استبانات"],1455,T(24.96),t,size=66,col=IV)
def s3(x,t):
    colorbg(x,3,t); t0=ls(3); step_badge(x,1,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,440,700)
    blit(x,sprite("مجال: الإنجاز الدراسي",34,NV,b'Black'),CXC,495,1,1)
    LV=[3,2,3,2]
    for j in range(4):
        y=580+j*92; rrect(x,CXC-340,y-36,680,76,22,(0.95,0.96,0.99,1),1)
        blit(x,sprite(f"مؤشر {ar(j+1)}",32,(50,60,90),b'Bold'),CXC+250,y,1,1)
        for d in range(4):
            on=seg(t,T(31.92)+0.3*j+0.1*d,T(32.1)+0.3*j+0.1*d)>0 and d<LV[j]
            circle(x,CXC-50-d*70,y,22,(0.16,0.36,0.85,1) if on else (0.85,0.87,0.91,1),1)
    ka=back(seg(t,T(35.2)-0.1,T(35.2)+0.4))
    if ka>0:
        x.save(); x.translate(CXC,1020); x.scale(S_(ka),S_(ka)); rrect(x,-300,-56,600,112,56,(0.95,0.42,0.30,1),1)
        blit(x,sprite("متوسط المجال  ٦٨٪",40,(255,255,254),b'Black'),0,-3,1,1); x.restore()
    x.restore()
    tl(x,["ثانيًا:","قدّر","كل","مؤشر"],1330,t0,t,size=88,col=IV,key="مؤشر",keycol=(14,32,80))
    tl(x,["ثم","احسب","متوسط","كل","مجال"],1455,T(34.8),t,size=70,col=IV)
def radar(x,cx,cy,Rr,vals,g,a=1,hl=0,labels=True):
    n=5; ang=[-math.pi/2+i*2*math.pi/n for i in range(n)]
    for lv in (0.25,0.5,0.75,1):
        poly(x,[(cx+Rr*lv*math.cos(q),cy+Rr*lv*math.sin(q)) for q in ang],(1,1,1,1),0.35*a,fill=False,lw=2)
    for q in ang: poly(x,[(cx,cy),(cx+Rr*math.cos(q),cy+Rr*math.sin(q))],(1,1,1,1),0.3*a,fill=False,lw=2,close=False)
    pts=[(cx+Rr*v/100*g*math.cos(q),cy+Rr*v/100*g*math.sin(q)) for v,q in zip(vals,ang)]
    if g>0:
        poly(x,pts,(1,0.82,0.35,1),0.35*a); poly(x,pts,(1,0.82,0.35,1),a,fill=False,lw=6)
        for i,p in enumerate(pts):
            col=(1,1,1,1)
            if hl>0:
                if vals[i]>=82: col=(0.3,0.9,0.55,1)
                elif vals[i]==min(vals): col=(1,0.5,0.3,1)
            circle(x,p[0],p[1],12+8*hl*(col!=(1,1,1,1)),col,a)
    if labels:
        for i,q in enumerate(ang):
            lx=cx+(Rr+95)*math.cos(q); ly=cy+(Rr+60)*math.sin(q)
            blit(x,sprite(SHORT[i],28,(255,255,254),b'Black'),lx,ly-14,1,a)
            if g>0.6: blit(x,sprite(ar(vals[i])+"٪",28,(255,230,160),b'Black'),lx,ly+20,1,a*cl((g-0.6)/0.4))
def s4(x,t):
    colorbg(x,4,t); t0=ls(4); step_badge(x,2,t,t0)
    k=eo(seg(t,t0-0.1,t0+0.4)); g=eio(seg(t,T(39.08),T(41.2)))
    radar(x,CXC,800,240,VAL,g,a=k)
    tl(x,["ثالثًا:","ارسمها","في","مخطط","واحد"],1330,t0,t,size=86,col=IV,key="مخطط",keycol=GL)
    tl(x,["فتظهر","الصورة","كاملة"],1455,T(41.76),t,size=72,col=IV)
def s5(x,t):
    colorbg(x,5,t); t0=ls(5); step_badge(x,3,t,t0)
    hl=eo(seg(t,T(45.2),T(46)))
    radar(x,CXC,720,190,VAL,1,a=1,hl=hl,labels=True)
    chip(x,CXC+200,1060,"قوة: التدريس • القيادة",back(seg(t,T(45.6),T(46.1))),bg=(0.2,0.7,0.45,1),fg=(255,255,254),size=30,ic=0xe8dc)
    chip(x,CXC-60,1145,"أولوية: الإنجاز الدراسي",back(seg(t,T(46.8),T(47.3))),bg=(0.95,0.5,0.2,1),fg=(255,255,254),size=30,ic=0xe153)
    kt=back(seg(t,T(49.44)-0.1,T(49.44)+0.4))
    if kt>0:
        p=(CXC+190*0.68*math.cos(-math.pi/2), 720+190*0.68*math.sin(-math.pi/2))
        pop_ring(x,p[0],p[1],60,seg(t,T(49.44),T(50.2)),1); pop_ring(x,p[0],p[1],90,seg(t,T(49.7),T(50.5)),1)
    tl(x,["رابعًا:","حدّد","القوة","والأولويات"],1330,t0,t,size=84,col=IV,key="والأولويات",keycol=GL)
    tl(x,["ابدأ","بما","يؤثر","في","تعلّم","الطلبة"],1455,T(48.76),t,size=66,col=IV,key="تعلّم",keycol=(14,32,80))
def s6(x,t):
    colorbg(x,6,t); t0=ls(6); step_badge(x,4,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,430,720)
    blit(x,sprite("خطة التطوير",36,NV,b'Black'),CXC,480,1,1)
    ROWS=[("هدف","رفع التحصيل في المهارات الضعيفة",56.56,0xe153),("إجراء","خطط علاجية وأنشطة أسبوعية",57.12,0xe8e5),
          ("مسؤول","فريق الإنجاز الدراسي",58.16,0xe7ef),("مؤشر نجاح","تحسّن ١٠٪ في الاختبارات القصيرة",59.16,0xe8e1),("موعد","نهاية الفصل الثاني",60.6,0xe855)]
    for j,(h,v,w,ic) in enumerate(ROWS):
        kk=eo(seg(t,T(w)-0.15,T(w)+0.3)); y=560+j*112
        rrect(x,CXC-360,y-46,720,96,24,(0.95,0.96,0.99,1),1)
        rrect(x,CXC+140,y-34,205,70,35,(0.85,0.65,0.3,1) if kk>0 else (0.86,0.88,0.92,1),1)
        blit(x,mi(ic,32,NAVY),CXC+310,y,1,1); blit(x,sprite(h,28,NV,b'Black'),CXC+225,y-2,1,1)
        if kk>0:
            sp=sprite(v,28,(40,50,80),b'Bold'); sc=min(1,440/sp['adv'])
            blit(x,sp,CXC+120-sp['adv']*sc/2-20*(1-kk),y-2,sc,kk)
    x.restore()
    tl(x,["خامسًا:","حوّل","كل","أولوية","إلى","خطة"],1330,t0,t,size=82,col=IV,key="خطة",keycol=GL)
    tl(x,["هدف","•","إجراء","•","مسؤول","•","مؤشر","•","موعد"],1455,T(56.56),t,size=58,col=IV)
def s7(x,t):
    sky(x,t,warm=0.3); t0=ls(7); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,720,320,k,t,12)
    # rotating improvement cycle around a growing radar
    g=lerp(0.0,1,eo(seg(t,t0,t0+1.2))); grow=eio(seg(t,T(64.56),T(67)))
    vals=[lerp(v,92,grow) for v in VAL]
    radar(x,540,720,170,vals,g,a=k,labels=False)
    for j,lab in enumerate(["خطّط","نفّذ","قِس"]):
        a0=t*0.6+j*2*math.pi/3
        x.new_path(); x.arc(540,720,285,a0,a0+1.6); x.set_line_width(12); rgba(LGOLD,k,x); x.stroke()
        e=a0+1.6; px,py=540+285*math.cos(e),720+285*math.sin(e)
        poly(x,[(px+28*math.cos(e+math.pi/2),py+28*math.sin(e+math.pi/2)),(px-22*math.cos(e),py-22*math.sin(e)),(px+22*math.cos(e),py+22*math.sin(e))],LGOLD,k)
        mx,my=540+285*math.cos(a0+0.8),720+285*math.sin(a0+0.8)
        kl=back(seg(t,T(63.04)+0.2*j,T(63.04)+0.5+0.2*j))
        if kl>0: chip(x,mx,my,lab,kl,bg=(1,1,1,1),size=30)
    qa=T(68.36); out=eio(seg(t,qa-0.3,qa))
    tl(x,["التحليل","بداية","التطوير…"],1180,T(64.56),t,size=88,col=GL,key="بداية",keycol=IV,out=out,cx=540)
    tl(x,["لا","نهايته"],1300,T(66.8),t,size=84,col=IV,out=out,cx=540)
    if t>qa-0.2: bubble_q(x,t,qa,["أي","مجال","تبدأ","به"],["مدرستك","هذا","العام؟"],T(69.48),T(71.2),"مجال")
DINGS=[(3.08,1568),(9.36,1319),(11.04,1397),(12.68,1568),(14.56,1760),(17.64,1976),(28.84,1175),(35.2,1568),(39.08,1760),(45.6,1568),(46.8,1319),(56.56,1760),(60.6,1976),(69.48,1976)]

SCENES=[s0,s1,s2,s3,s4,s5,s6,s7]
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
