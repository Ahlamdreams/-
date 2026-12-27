# Reel v27: Muse in WhatsApp — full-bleed story style (framed night opener, coloured scenes, bold transitions, single closing scene)
import sys,os,math,subprocess,numpy as np,cairo
HERE=os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0,HERE+'/../v26code'); sys.path.insert(0,HERE+'/../v27code')
import reel26 as N
from reel26 import (R,B,W,H,FPS,cl,seg,eo,eio,back,lerp,circle,rrect,poly,radial,sprite,blit,mi,pop_ring,LBLUE,LGOLD,GOLD,
                    S_,G,sparkles,NAVY,BLUEC,text_line,top_logo,bottom_handle,init,sky,IV,GL)
from render import (fluffy,hidden_list,wa_phone,wa_wall,wa_header,wa_input,wa_bubble,ticks,hand,ripple,result,CMDS,ring,ban,
                    icon_disc,WA_TXT,WA_GRAY)
CMDS=[('اعمل فيديو قصيرًا يشرح درسي',0xe04b),('ذكّرني غدًا بموعد الحصة',0xe855),('رتّب أفكاري في خطة واضحة',0xe065),('صمّم بطاقة تحفيز لطلابي',0xe40a)]
from PIL import Image
from multiprocessing import Pool
TEMPO=1.0; OFF=1.4; VOICE_LEN=52.48
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.6; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B,N): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=740
CXC=600
L=[(0,4.48),(4.96,11.04),(11.44,15.2),(15.52,18.56),(18.68,23.28),(23.68,28.56),(29.04,34.8),(35.28,40.48),(40.6,45.6),(45.84,52.56)]
def ls(i): return T(L[i][0])
def le(i): return T(L[i][1])
SC=[0,ls(2)-0.3,ls(3)-0.25,ls(4)-0.25,ls(5)-0.25,ls(6)-0.25,ls(7)-0.25,ls(8)-0.25,ls(9)-0.25]
KINDS=[None,'burst','diag','push','zoom','diag','push','zoom','doors']
PAL={1:((0.03,0.42,0.46),(0.05,0.62,0.6)),2:((0.22,0.10,0.42),(0.42,0.18,0.55)),3:((0.86,0.36,0.34),(0.98,0.58,0.42)),
     4:((0.10,0.32,0.78),(0.30,0.62,0.98)),5:((0.06,0.48,0.30),(0.20,0.70,0.45)),6:((0.92,0.48,0.10),(1.0,0.70,0.30)),7:((0.45,0.10,0.32),(0.72,0.22,0.42))}
def colorbg(x,i,t):
    N.BGS[i]=PAL[i]; N.colorbg(x,i,t)
def tl(x,words,y,t0,t,**k): text_line(x,words,y,t0-0.08,t,cx=k.pop('cx',CXC),**k)
def side_cmds(x,t):
    a=eo(seg(t,SC[2]-0.3,SC[2]+0.3))*(1-eio(seg(t,SC[8]+0.1,SC[8]+0.6)))
    if a<=0: return
    ys=[560,800,1040,1280]
    poly(x,[(112,ys[0]),(112,ys[-1])],(1,0.9,0.6,1),0.35*a,fill=False,lw=3,close=False)
    for i,y in enumerate(ys):
        on=t>=SC[3+i]; k=seg(t,SC[3+i],SC[3+i]+0.6)
        r=lerp(30,40,eo(k)) if on else 28
        circle(x,112,y,r,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,mi(CMDS[i][1],int(r*1.1),(14,32,80) if on else (60,70,110)),112,y,1,a)
        if on: pop_ring(x,112,y,56,k,a)
# ---------- scenes ----------
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    # soft, slightly muted night: long opener (two sentences)
    k=back(seg(t,0.5,1.5)); km=back(seg(t,ls(1)-0.1,ls(1)+0.5)); kp=k*(1-eio(seg(t,ls(1)-0.3,ls(1)+0.1)))
    if kp>0:   # phone with a glowing question mark
        x.save(); x.translate(540,720); x.scale(0.62*S_(kp),0.62*S_(kp)); radial(x,0,0,520,GOLD,0.22)
        wa_phone(x,1); hidden_list(x,1,t,0)
        circle(x,0,-40,120,LGOLD,0.95); blit(x,sprite("؟",170,NAVY,b'Black'),0,-52,1,1); pop_ring(x,0,-40,140,seg(t,T(3.84),T(3.84)+0.6),1)
        x.restore()
    if km>0:
        sparkles(x,540,700,300,km,t,12); fluffy(x,540,700,190*km,1,t)
        kb=back(seg(t,T(9.12)-0.1,T(9.12)+0.4))
        if kb>0:   # "agent" badge
            x.save(); x.translate(720,860); x.scale(S_(kb),S_(kb)); rrect(x,-120,-38,240,76,38,LGOLD,1)
            blit(x,sprite("وكيل ذكي",36,NAVY,b'Black'),0,-3,1,1); x.restore()
    out=eio(seg(t,ls(1)-0.3,ls(1)))
    tl(x,["هل","تعرف","أنّ","في","واتساب","الآن…"],1150,ls(0),t,size=72,col=IV,key="واتساب",keycol=GL,out=out,cx=540)
    tl(x,["مساعدًا","شخصيًّا","ذكيًّا؟"],1280,T(2.6),t,size=96,col=GL,out=out,cx=540)
    if t>ls(1)-0.3:
        out2=0
        tl(x,["اسمه","Muse…","وليس","مجرد","محادثة"],1150,ls(1),t,size=74,col=IV,key="Muse…",keycol=GL,cx=540)
        tl(x,["بل","وكيل","ينجز","عنك"],1280,T(8.88),t,size=100,col=GL,key="وكيل",keycol=IV,cx=540)
def s1(x,t):
    colorbg(x,1,t)
    tap=T(12.04); chat=tap+0.7
    x.save(); x.translate(CXC,770); x.scale(0.88,0.88)
    if t<chat+0.4:
        a=1-eio(seg(t,chat,chat+0.4))
        x.push_group(); hidden_list(x,1,t,seg(t,ls(2)-0.2,ls(2)+0.3))
        hm=eo(seg(t,tap-0.9,tap-0.25)); p=seg(t,tap-0.25,tap+0.15)
        if hm>0: hand(x,lerp(120,-150,hm),lerp(480,150,hm),0.9,hm*(1-seg(t,tap+0.3,tap+0.6)),press=math.sin(math.pi*p))
        ripple(x,-172,120,seg(t,tap-0.05,tap+0.45),1)
        x.pop_group_to_source(); x.paint_with_alpha(a)
    if t>chat:
        a=eio(seg(t,chat,chat+0.4))
        x.push_group(); wa_phone(x,1); wa_wall(x,1,t); wa_header(x,1,t,0)
        kg=back(seg(t,chat+0.3,chat+0.7))
        if kg>0:
            x.save(); x.translate(-218,-300); x.scale(S_(kg),S_(kg)); wa_bubble(x,'in',0,0,400,96,1)
            s_=sprite("أهلًا! أنا Muse",28,WA_TXT,b'Black'); blit(x,s_,380-s_['adv']/2,30,1,1)
            s_=sprite("ماذا تريد أن أنجز لك؟",24,WA_TXT,b'Regular'); blit(x,s_,380-s_['adv']/2,66,1,1); x.restore()
        pr=seg(t,T(13.92),T(13.92)+0.9); wa_input(x,1,t,"مرحبًا Muse" if pr>0 else None,pr)
        x.pop_group_to_source(); x.paint_with_alpha(a)
    x.restore()
    tl(x,["اضغط","أيقونته","في","واتساب"],1330,ls(2),t,size=80,col=IV,key="اضغط",keycol=GL)
    tl(x,["واكتب","له","ما","تريد"],1450,T(13.92),t,size=80,col=IV,key="تريد",keycol=GL)
LAB=['فيديو','مذكّر','وكيل ينجز','تصميم']
def s2(x,t):
    colorbg(x,2,t)
    k=back(seg(t,ls(3)-0.1,ls(3)+0.4))
    if k>0:
        x.save(); x.translate(CXC,600); x.scale(S_(k),S_(k)); radial(x,0,0,330,GOLD,0.35); circle(x,0,0,140,LGOLD,1)
        blit(x,sprite("٤",190,NAVY,b'Black'),0,-8,1,1); x.restore(); pop_ring(x,CXC,600,170,seg(t,ls(3),ls(3)+0.6),1)
    for j,lab in enumerate(LAB):
        kc=back(seg(t,T(16.56)+j*0.2,T(16.56)+0.45+j*0.2))
        if kc<=0: continue
        cx=CXC+(1-2*(j%2))*175; cy=880+(j//2)*120; sp=sprite(lab,38,NAVY,b'Black'); w=sp['adv']+110
        x.save(); x.translate(cx,cy); x.scale(S_(kc),S_(kc)); rrect(x,-w/2,-42,w,84,42,(1,1,1,1),1)
        blit(x,mi(CMDS[j][1],40,BLUEC),w/2-38,0,1,1); blit(x,sp,-20,-3,1,1); x.restore()
    tl(x,["جرّب","معه","هذه","الأفكار","الأربعة"],1300,ls(3),t,size=82,col=IV,key="الأربعة",keycol=GL)
CAP=[(["اطلب","منه","فيديو"],["يشرح","فكرة","درسك"]),(["اجعله","مذكِّرك"],["ذكّرني","غدًا","بموعد","الحصة"]),
     (["وكيل","ينجز","عنك"],["رتّب","أفكاري","في","خطة"]),(["اطلب","منه","تصميمًا"],["لبطاقة","تحفيز","لطلابك"])]
CAPKEY=["فيديو","مذكِّرك","وكيل","تصميمًا"]
SUBW=[21.76,26.64,32.6,38.04]; CMDW=[19.64,24.84,30.36,36.44]
REPLY=['جهّزت لك فيديو الدرس 🎬','تم! سأذكّرك غدًا','هذه خطتك في ٣ خطوات:','بطاقة التحفيز جاهزة:']
def result_new(x,i,a,t,t0):
    k=lambda d: eo(seg(t,t0+d,t0+d+0.4))
    if i==0:   # video player
        rrect(x,-190,-10,380,214,18,(0.10,0.18,0.42,1),a)
        g=k(0.1); circle(x,0,97,46*back(seg(t,t0,t0+0.5)),LGOLD,a); blit(x,mi(0xe037,56,(14,32,80)),4,97,1,a*g)
        blit(x,sprite("فكرة الدرس في دقيقة",24,(255,255,254),b'Bold'),0,30,1,a*g)
        rrect(x,-170,180,340,8,4,(1,1,1,1),0.3*a); rrect(x,-170,180,340*cl(seg(t,t0+0.4,t0+3.5)),8,4,LGOLD,a)
    elif i==1: # reminder card
        rrect(x,-190,0,380,200,22,(1,0.97,0.88,1),a)
        sw=math.sin(t*14)*0.25*(1-seg(t,t0+0.6,t0+1.4))
        x.save(); x.translate(130,70); x.rotate(sw); circle(x,0,0,48,LGOLD,a); blit(x,mi(0xe855,58,(14,32,80)),0,0,1,a); x.restore()
        blit(x,sprite("غدًا",30,(40,50,80),b'Bold'),-30,50,1,a*k(0.2)); blit(x,sprite("٧:٣٠ ص",44,(16,50,140),b'Black'),-40,100,1,a*k(0.3))
        blit(x,sprite("موعد الحصة",28,(40,50,80),b'Bold'),0,160,1,a*k(0.45))
    elif i==2: # plan checklist
        for j,st in enumerate(["الهدف","الأنشطة","التقييم"]):
            y=20+j*66; kk=k(0.25*j); rrect(x,-190,y,380,54,16,(0.93,0.96,1,1),a*kk)
            blit(x,sprite(f"{'١٢٣'[j]}. {st}",28,(30,40,70),b'Bold'),40,y+26,1,a*kk)
            done=seg(t,t0+0.6+0.4*j,t0+0.9+0.4*j)
            circle(x,150,y+27,18,(0.15,0.68,0.45,1) if done>0 else (0.8,0.82,0.86,1),a*kk)
            if done>0: blit(x,mi(0xe5ca,26,(255,255,254)),150,y+27,back(done),a)
    else:      # motivation card
        g=cairo.LinearGradient(-190,0,190,210); g.add_color_stop_rgb(0,0.23,0.36,0.85); g.add_color_stop_rgb(1,0.55,0.32,0.85)
        N.rr_path(x,-190,0,380,210,24) if hasattr(N,'rr_path') else x.rectangle(-190,0,380,210); x.set_source(g); x.fill()
        for j in range(5):
            kk=back(seg(t,t0+0.1*j,t0+0.4+0.1*j)); an=j*1.25+t*0.6
            if kk>0: blit(x,mi(0xe838,30,(247,198,80)),150*math.cos(an)*0.9,105+75*math.sin(an)*0.8,kk,a)
        blit(x,sprite("أنتِ قادرة!",50,(255,255,254),b'Black'),0,88,back(seg(t,t0+0.2,t0+0.6)),a)
        blit(x,sprite("خطوة صغيرة كل يوم",26,(247,198,80),b'Bold'),0,150,1,a*k(0.5))
def cmd_scene(i):
    def fn(x,t):
        colorbg(x,3+i,t)
        t0=ls(4+i); tc=T(CMDW[i]); send=tc+1.0
        kn=back(seg(t,t0-0.1,t0+0.35))
        if kn>0:
            x.save(); x.translate(CXC-300,300); x.scale(S_(kn),S_(kn)); circle(x,0,0,62,LGOLD,1); blit(x,sprite("١٢٣٤"[i],70,NAVY,b'Black'),0,-4,1,1); x.restore()
        x.save(); x.translate(CXC+20,800); x.scale(0.84,0.84)
        wa_phone(x,1); wa_wall(x,1,t); typing=1 if send+0.5<t<send+1.3 else 0; wa_header(x,1,t,typing)
        pr=seg(t,tc-0.4,send-0.15); wa_input(x,1,t,CMDS[i][0] if t<send else None,pr)
        if t>send:
            k=seg(t,send,send+0.3); sp=sprite(CMDS[i][0],26,WA_TXT,b'Bold'); w_=min(440,sp['adv']+100); y=-300+lerp(40,0,eo(k))
            wa_bubble(x,'out',218-w_,y,w_,62,eo(k)); blit(x,sp,218-w_/2+20,y+28,min(1,(w_-80)/sp['adv']),eo(k)); ticks(x,218-w_+40,y+44,eo(k),blue=t>send+0.6)
            ripple(x,200,348,seg(t,send-0.1,send+0.4),1)
        if send+0.5<t<send+1.3:
            wa_bubble(x,'in',-218,-210,110,56,1)
            for j in range(3): circle(x,-188+j*25,-182,7,(0.6,0.62,0.65,1),0.4+0.6*abs(math.sin(t*8-j)))
        kr=seg(t,send+1.2,send+1.6)
        if kr>0 and back(kr)>0.06:
            k=back(kr); x.save(); x.translate(-218,-210); x.scale(S_(k),S_(k)); wa_bubble(x,'in',0,0,436,330,1)
            rs=sprite(REPLY[i],26,WA_TXT,b'Bold'); blit(x,rs,410-rs['adv']/2,34,1,1)
            x.save(); x.translate(218,70); result_new(x,i,1,t,send+1.4); x.restore(); x.restore()
        hk=seg(t,tc-0.6,tc-0.3)*(1-seg(t,send+0.2,send+0.5))
        if hk>0:
            tap=abs(math.sin(t*14)) if t<send-0.2 else math.sin(math.pi*seg(t,send-0.15,send+0.1))
            px=lerp(40,200,eo(seg(t,send-0.35,send-0.15))) if t>send-0.35 else 40+30*math.sin(t*9)
            hand(x,px,355+40*(1-hk),0.75,hk,press=tap)
        x.restore()
        tl(x,CAP[i][0],1330,t0,t,size=88,col=IV,key=CAPKEY[i],keycol=(14,32,80) if i in (0,3) else GL)
        tl(x,CAP[i][1],1455,T(SUBW[i]),t,size=70,col=IV)
    return fn
def s7(x,t):
    colorbg(x,7,t)
    t0=ls(8); w_b=T(42.64); w_s=T(44.16)
    k=back(seg(t,t0-0.1,t0+0.4))
    if k>0:
        x.save(); x.translate(CXC,640); x.scale(S_(k),S_(k)); radial(x,0,0,330,GOLD,0.3); circle(x,0,0,150,(1,1,1,1),0.96)
        blit(x,mi(0xe8e8,160,BLUEC),0,0,1,1); x.restore()
    for j,(ic,wt) in enumerate(((0xe7fd,w_b),(0xe80c,w_s))):
        cx=CXC+(-1 if j==0 else 1)*210; kd=back(seg(t,wt-0.3,wt+0.1))
        if kd>0:
            x.save(); x.translate(cx,960); x.scale(S_(kd),S_(kd)); circle(x,0,0,80,(1,1,1,1),0.95); blit(x,mi(ic,86,BLUEC),0,0,1,1); x.restore()
            ban(x,cx,960,105,seg(t,wt,wt+0.6),1,lw=11)
    tl(x,["وتذكّر:","لا","تشاركه"],1300,t0,t,size=88,col=IV,key="وتذكّر:",keycol=GL)
    tl(x,["بيانات","شخصية","أو","بيانات","طلابك"],1430,w_b,t,size=74,col=IV,key="طلابك",keycol=GL)
def s8(x,t):
    sky(x,t,warm=0.3)
    t0=ls(9); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,700,300,k,t,12)
    for j,(lab,ic) in enumerate(CMDS):
        an=t*0.5+j*math.pi/2; kk=back(seg(t,t0+0.2+j*0.12,t0+0.6+j*0.12))
        if kk>0: icon_disc(x,ic,540+290*math.cos(an),700+290*math.sin(an)*0.9,52,kk,1,gold=(j%2==0))
    fluffy(x,540,700,200*back(seg(t,t0-0.2,t0+0.5)),1,t)
    qa=T(49.2)
    out=eio(seg(t,qa-0.2,qa))
    tl(x,["احفظ","الفيديو","وجرّب","الآن"],1180,t0,t,size=90,col=GL,key="الآن",keycol=IV,out=out,cx=540)
    if t>qa-0.2:
        kq=back(seg(t,qa-0.1,qa+0.4),1.3)
        if kq>0:
            x.save(); x.translate(540,1230); x.scale(S_(kq),S_(kq))
            rrect(x,-410,-110,820,220,50,(1,1,1,1),0.96); poly(x,[(-220,106),(-260,170),(-150,106)],(1,1,1,1),0.96); x.restore()
            tl(x,["ما","أول","مهمة"],1180,T(49.52),t,size=70,col=NAVY,key="مهمة",keycol=BLUEC,cx=540)
            tl(x,["ستعطيها","لـ","Muse؟"],1280,T(50.96),t,size=70,col=NAVY,cx=540)
    blit(x,sprite("الصورة: Meta",22,(200,205,225),b'Regular'),540,1600,1,0.8*k)
SCENES=[s0,s1,s2]+[cmd_scene(i) for i in range(4)]+[s7,s8]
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
