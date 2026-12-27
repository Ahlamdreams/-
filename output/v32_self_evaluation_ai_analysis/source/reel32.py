# Reel v27: Muse in WhatsApp — full-bleed story style (framed night opener, coloured scenes, bold transitions, single closing scene)
import sys,os,math,subprocess,numpy as np,cairo
HERE=os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0,HERE+'/../v26code'); sys.path.insert(0,HERE+'/../v27code')
import reel26 as N
from reel26 import (R,B,W,H,FPS,cl,seg,eo,eio,back,lerp,circle,rrect,poly,radial,sprite,blit,mi,pop_ring,LBLUE,LGOLD,GOLD,
                    S_,G,sparkles,NAVY,BLUEC,text_line,top_logo,bottom_handle,init,sky,IV,GL)
from render import (fluffy,hidden_list,wa_phone,wa_wall,wa_header,wa_input,wa_bubble,ticks,hand,ripple,result,CMDS,ring,ban,
                    icon_disc,WA_TXT,WA_GRAY)
CMDS=[('اجمع المصادر',0xe2c7),('صنّف حسب المجالات',0xe3ec),('قارن المصادر',0xe8e1),('الحكم مع الدليل',0xe8e8),('الأولويات والخطة',0xe153)]
from PIL import Image
from render import rgba
from multiprocessing import Pool
TEMPO=1.06; OFF=1.4; VOICE_LEN=67.77
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.6; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B,N): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=740
CXC=600
L=[(0, 10), (10.04, 23.52), (23.56, 31.6), (31.8, 42.16), (42.24, 50.72), (50.88, 60), (60.08, 67.36), (67.4, 71.84)]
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
SRC=[("استمارات تطوير الأداء",0xe85d,13.92),("تقرير الجودة",0xe8e8,15.96),("الزيارات الإشرافية",0xe86e,17.36),("نتائج الاختبارات",0xe26b,19.12),("الاستبانات",0xe801,20.2)]
DSH=[("الإنجاز",0xe80c),("النمو",0xe87d),("التدريس",0xe85d),("المناخ",0xe545),("القيادة",0xe84f)]
def doc(x,cx,cy,s,ic,a=1,lab=None):
    x.save(); x.translate(cx,cy); x.scale(s,s)
    rrect(x,-70,-90,140,180,18,(1,1,1,1),0.96*a); blit(x,mi(ic,56,BLUEC),0,-30,1,a)
    for j in range(3): rrect(x,-45,15+j*22,90 if j<2 else 60,10,5,(0.84,0.87,0.93,1),a)
    x.restore()
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    for j,(nm,ic,_) in enumerate(SRC):
        kk=back(seg(t,0.4+0.15*j,0.9+0.15*j))
        if kk<=0: continue
        an=j*2*math.pi/5-math.pi/2+0.15*math.sin(t*0.5); r=250
        doc(x,540+r*math.cos(an),720+r*0.95*math.sin(an)+8*math.sin(t*1.5+j),0.75*S_(kk),ic,1)
    kq=back(seg(t,1.2,1.8)); ka=back(seg(t,T(4.84)-0.1,T(4.84)+0.4))
    if kq>0 and ka<0.5:
        x.save(); x.translate(540,720); x.scale(S_(kq)*(1-ka*2),S_(kq)*(1-ka*2)); circle(x,0,0,90,LGOLD,1); blit(x,sprite("؟",120,NAVY,b'Black'),0,-12,1,1); x.restore()
    if ka>0:
        x.save(); x.translate(540,720); x.scale(S_(ka),S_(ka)); radial(x,0,0,300,(0.6,0.5,1),0.5); circle(x,0,0,110,(1,1,1,1),1); blit(x,mi(0xe65f,120,(110,80,230)),0,0,1,1); x.restore()
        for j in range(5):
            an=j*2*math.pi/5-math.pi/2; e=seg(t,T(6.4)+0.1*j,T(7.2)+0.1*j)
            if 0<e<1: circle(x,lerp(540+250*math.cos(an),540,e),lerp(720+237*math.sin(an),720,e),10,LGOLD,1-e)
    out=0
    tl(x,["ملف","التقويم","الذاتي","مليء","بالأدلة…"],1150,ls(0),t,size=70,col=IV,key="بالأدلة…",keycol=GL,cx=540)
    tl(x,["كيف","يحلّله","الذكاء","الاصطناعي؟"],1280,T(3.76),t,size=90,col=GL,key="الذكاء",keycol=IV,cx=540)
def s1(x,t):
    colorbg(x,1,t); t0=ls(1); step_badge(x,0,t,t0)
    fly=T(21.0)
    for j,(nm,ic,w) in enumerate(SRC):
        ka=back(seg(t,T(w)-0.15,T(w)+0.3)); fl=eio(seg(t,fly+0.1*j,fly+0.6+0.1*j))
        if ka<=0 or fl>=1: continue
        y=lerp(470+j*92,820,fl); cx=lerp(CXC+60,CXC,fl); sc=S_(ka)*(1-0.7*fl)
        x.save(); x.translate(cx,y); x.scale(sc,sc); sp=sprite(nm,32,NV,b'Black'); w_=sp['adv']+120
        rrect(x,-w_/2,-36,w_,72,36,(1,1,1,1),0.97); blit(x,mi(ic,36,BLUEC),w_/2-38,0,1,1); blit(x,sp,-20,-3,1,1); x.restore()
    kf=back(seg(t,fly+0.3,fly+0.9))
    if kf>0:
        x.save(); x.translate(CXC,850); x.scale(S_(kf),S_(kf)); radial(x,0,0,320,GOLD,0.35)
        rrect(x,-210,-150,170,60,20,(0.95,0.72,0.3,1),1); rrect(x,-210,-120,420,260,30,(0.98,0.78,0.35,1),1)
        blit(x,sprite("ملف واحد",44,NAVY,b'Black'),0,0,1,1); x.restore()
    chip(x,CXC,1140,"بعد إخفاء الأسماء",back(seg(t,T(21.8)-0.1,T(21.8)+0.3)),bg=(1,1,1,1),fg=(200,60,50),size=34,ic=0xe8f5)
    tl(x,["أولًا:","اجمع","مصادرك","في","ملف","واحد"],1330,t0,t,size=84,col=IV,key="ملف",keycol=GL)
    tl(x,["استمارات","•","تقارير","•","زيارات","•","نتائج","•","استبانات"],1455,T(13.92),t,size=56,col=IV)
def prompt_box(x,t,y,lines,t0,t1):
    pr=seg(t,t0,t1)
    if pr<=0: return
    h=60+52*len(lines); rrect(x,CXC-370,y,740,h,30,(1,1,1,1),0.97)
    blit(x,mi(0xe65f,40,(110,80,230)),CXC+325,y+40,1,1)
    for i,l in enumerate(lines):
        sp=sprite(l,32,NV,b'Bold'); q=cl(pr*len(lines)-i)
        if q>0:
            x.save(); w=sp['adv']; x.rectangle(CXC+290-w*q,y+20+i*52,w*q+4,52); x.clip(); blit(x,sp,CXC+290-w/2,y+46+i*52,1,1); x.restore()
def s2(x,t):
    colorbg(x,2,t); t0=ls(2); step_badge(x,1,t,t0)
    prompt_box(x,t,430,["«صنّف كل دليل تحت مجاله","من المجالات الخمسة»"],T(27),T(29.4))
    for j,(nm,ic) in enumerate(DSH):
        kk=back(seg(t,T(29.8)+0.12*j,T(29.8)+0.5+0.12*j))
        if kk<=0: continue
        cx=CXC+280-j*140
        x.save(); x.translate(cx,880); x.scale(S_(kk),S_(kk))
        rrect(x,-60,-200,120,330,30,(1,1,1,1),0.22); circle(x,0,-150,40,LGOLD,1); blit(x,mi(ic,44,NAVY),0,-150,1,1)
        blit(x,sprite(nm,26,(255,255,254),b'Black'),0,165,1,1)
        for q in range(3):
            d=eo(seg(t,T(30.4)+0.15*q+0.1*j,T(30.9)+0.15*q+0.1*j))
            if d>0: rrect(x,-42,lerp(-260,90-q*55,d),84,44,12,[(0.98,0.6,0.4,1),(0.55,0.75,1,1),(0.6,0.9,0.7,1)][q],1)
        x.restore()
    tl(x,["ثانيًا:","أعطه","الإطار"],1330,t0,t,size=88,col=IV,key="الإطار",keycol=GL)
    tl(x,["كل","دليل","تحت","مجاله"],1455,T(27),t,size=72,col=IV)
def s3(x,t):
    colorbg(x,3,t); t0=ls(3); step_badge(x,2,t,t0)
    V=[("زيارة إشرافية",0,-110),("استبانة",-115,85),("نتائج",115,85)]
    cx0,cy0=CXC,800
    for j,(nm,dx,dy) in enumerate(V):
        kk=back(seg(t,T(34.64)-0.4+0.2*j,T(34.64)+0.1+0.2*j))
        if kk<=0: continue
        circle(x,cx0+dx,cy0+dy,175*kk,(1,1,1,1),0.25); circle(x,cx0+dx,cy0+dy,175*kk,(1,1,1,1),0.9,fill=False,lw=5)
        lx=cx0+dx*2.0; ly=cy0+dy*2.0+(0 if dy<0 else 30)
        blit(x,sprite(nm,32,(255,255,254),b'Black'),lx,ly-(40 if dy<0 else 0),1,cl(kk))
    kg=back(seg(t,T(37.8)-0.1,T(37.8)+0.4))
    if kg>0:
        radial(x,cx0,cy0+20,170,GOLD,0.7*cl(kg)); x.save(); x.translate(cx0,cy0+20); x.scale(S_(kg),S_(kg)); circle(x,0,0,58,LGOLD,1); blit(x,mi(0xe5ca,64,NAVY),0,0,1,1); x.restore()
    kc=back(seg(t,T(36.56)-0.1,T(36.56)+0.4))
    chip(x,CXC+230,470,"تعارض!",kc,bg=(0.85,0.2,0.2,1),fg=(255,255,254),size=32,ic=0xe002)
    chip(x,CXC,1130,"حكم قوي = ٣ مصادر تتفق",back(seg(t,T(40.4)-0.1,T(40.4)+0.4)),bg=LGOLD,size=32)
    tl(x,["ثالثًا:","أين","تتفق؟","وأين","تتعارض؟"],1330,t0,t,size=82,col=IV,key="تتفق؟",keycol=(14,32,80))
    tl(x,["الحكم","الأقوى","=","٣","مصادر"],1455,T(37.8),t,size=70,col=IV)
def s4(x,t):
    colorbg(x,4,t); t0=ls(4); step_badge(x,3,t,t0)
    k=back(seg(t,t0,t0+0.5)); x.save(); x.translate(CXC,800); x.scale(S_(k),S_(k)); x.translate(-CXC,-800)
    panel(x,440,700)
    blit(x,sprite("مجال: التدريس والتقويم",36,NV,b'Black'),CXC,500,1,1)
    for j,(lab,col,ic,txt,src,w) in enumerate((("قوة",(0.15,0.62,0.42,1),0xe8dc,"تنوّع استراتيجيات التدريس","المصدر: زيارات إشرافية + استبانة",46.6),
                                               ("تحسين",(0.95,0.5,0.15,1),0xe8e5,"التغذية الراجعة للطالبات","المصدر: نتائج + زيارات إشرافية",47.8))):
        kk=eo(seg(t,T(w)-0.15,T(w)+0.35)); y=600+j*250
        if kk<=0: continue
        rrect(x,CXC-350,y,700,220,28,(0.96,0.97,0.99,1),kk); rrect(x,CXC+170,y+20,160,60,30,col,kk)
        blit(x,mi(ic,32,(255,255,254)),CXC+300,y+50,1,kk); blit(x,sprite(lab,30,(255,255,254),b'Black'),CXC+235,y+48,1,kk)
        sp=sprite(txt,36,NV,b'Black'); blit(x,sp,CXC+330-sp['adv']/2,y+120,1,kk)
        ks=back(seg(t,T(49.28)+0.2*j,T(49.28)+0.5+0.2*j))
        if ks>0:
            ss=sprite(src,26,(16,60,170),b'Bold'); w_=ss['adv']+40
            x.save(); x.translate(CXC+330-w_/2,y+180); x.scale(S_(ks),S_(ks)); rrect(x,-w_/2,-24,w_,48,24,(0.88,0.92,1,1),1); blit(x,ss,0,-2,1,1); x.restore()
    x.restore()
    tl(x,["رابعًا:","الحكم","مع","الدليل"],1330,t0,t,size=88,col=IV,key="الدليل",keycol=GL)
    tl(x,["قوة","•","تحسين","•","مع","ذكر","المصدر"],1455,T(46.6),t,size=66,col=IV)
def s5(x,t):
    colorbg(x,5,t); t0=ls(5); step_badge(x,4,t,t0)
    P=["مهارات التفكير العليا","التغذية الراجعة","متابعة الطالبات المتعثرات"]
    for j,p in enumerate(P):
        kk=back(seg(t,T(53.72)+0.35*j,T(53.72)+0.75+0.35*j))
        if kk<=0: continue
        y=520+j*190; x.save(); x.translate(CXC,y); x.scale(S_(kk),S_(kk))
        rrect(x,-370,-75,740,150,36,(1,1,1,1),0.97); circle(x,300,0,48,LGOLD,1); blit(x,sprite(ar(j+1),52,NAVY,b'Black'),300,-5,1,1)
        sp=sprite(p,34,NV,b'Black'); blit(x,sp,220-sp['adv']/2,-5,1,1)
        kp=back(seg(t,T(57.76)+0.2*j,T(58.2)+0.2*j))
        if kp>0:
            x.save(); x.translate(-285,0); x.scale(S_(kp),S_(kp)); rrect(x,-65,-30,130,60,30,(0.15,0.62,0.42,1),1)
            blit(x,sprite("خطة",28,(255,255,254),b'Black'),0,-2,1,1); x.restore()
        x.restore()
    tl(x,["خامسًا:","أهم","٣","أولويات"],1330,t0,t,size=88,col=IV,key="أولويات",keycol=GL)
    tl(x,["تؤثر","في","تعلّم","الطلبة","+","خطة"],1455,T(55.6),t,size=68,col=IV)
def s6(x,t):
    sky(x,t,warm=0.3); t0=ls(6); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,720,300,k,t,12)
    ka=back(seg(t,t0+0.1,t0+0.6)); kb=back(seg(t,t0+0.4,t0+0.9)); kl=[back(seg(t,T(64.64)-0.2,T(64.64)+0.3)),back(seg(t,T(65.68)-0.2,T(65.68)+0.3))]
    for li,(kk,cx,ic,col,lab) in enumerate(((ka,330,0xe65f,(110,80,230),"يحلّل"),(kb,750,0xf233,(16,60,170),"القرار لكم"))):
        if kk<=0: continue
        x.save(); x.translate(cx,720); x.scale(S_(kk),S_(kk)); radial(x,0,0,240,GOLD,0.3); circle(x,0,0,120,(1,1,1,1),1); blit(x,mi(ic,130,col),0,0,1,1); x.restore()
        chip(x,cx,900,lab,kl[li],bg=LGOLD,size=34)
    kd=eo(seg(t,t0,t0+0.6))
    if kd>0:
        for j in range(2):
            e=(t*0.8+j*0.5)%1; px=lerp(470,610,e) if j==0 else lerp(610,470,e); py=700 if j==0 else 745
            circle(x,px,py,10,LGOLD,kd*math.sin(math.pi*e))
    qa=T(67.4); out=eio(seg(t,qa-0.3,qa))
    tl(x,["راجعوا","وناقشوا…"],1180,t0,t,size=96,col=GL,out=out,cx=540)
    tl(x,["الذكاء","الاصطناعي","يحلّل…","والقرار","لكم"],1300,T(63.2),t,size=66,col=IV,key="لكم",keycol=GL,out=out,cx=540)
    if t>qa-0.2: bubble_q(x,t,qa,["أي","مصدر","تعتمد","عليه"],["مدرستك","أكثر؟"],T(68.52),T(70.4),"مصدر")
DINGS=[(4.84,1760),(13.92,1319),(15.96,1397),(17.36,1568),(19.12,1760),(20.2,1976),(21.8,1175),(29.8,1568),(34.64,1319),(36.56,1047),(37.8,1760),(46.6,1568),(47.8,1319),(53.72,1568),(57.76,1976),(65.68,1760),(68.52,1976)]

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
