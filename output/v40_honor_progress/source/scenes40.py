RED=(0.88,0.2,0.25); GRN=(0.15,0.62,0.42); BLU=(0.13,0.4,0.8); AMB=(0.95,0.6,0.15); GRY=(0.72,0.74,0.8); PUR=(0.55,0.25,0.75)
def person(x,cx,cy,s,c,a=1):
    if a<=0: return
    x.save(); x.translate(cx,cy); x.scale(s,s)
    circle(x,0,-38,24,c+(1,),a); rrect(x,-34,-8,68,60,30,c+(1,),a); x.restore()
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.3,1.0)); rw=V(5.2); kr=eio(seg(t,rw,rw+1.6))
    def scard():
        radial(x,0,0,260,GOLD,0.35)
        rrect(x,-300,-230,600,460,30,(1,1,1,1),0.97)
        person(x,-170,-110,1.1,BLU)
        blit(x,sprite("الطالب (أ)",30,(14,32,80),b'Black'),80,-130,1,1)
        # chart
        x0,x1,yb=-240,240,160
        poly(x,[(x0,yb),(x1,yb)],(0.8,0.82,0.88,1),1,fill=False,lw=3,close=False)
        v0,v1=0.35,0.65
        p0=(x1-60,yb-260*v0); p1=(x0+60,yb-260*v1)
        if kr<=0:
            blit(x,sprite("٦٥٪",110,(14,32,80),b'Black'),40,40,1,1)
        else:
            blit(x,sprite("٦٥٪",110,(14,32,80),b'Black'),40,40,1,1-kr)
            q=kr; px=lerp(p0[0],p1[0],q); py=lerp(p0[1],p1[1],q)
            poly(x,[p0,(px,py)],GRN+(1,),1,fill=False,lw=10,close=False)
            circle(x,*p0,16,RED+(1,),kr); blit(x,sprite("٣٥٪",34,(200,40,50),b'Black'),p0[0],p0[1]+40,1,kr)
            circle(x,px,py,16,GRN+(1,),1)
            if q>0.95: blit(x,sprite("٦٥٪",34,(30,120,70),b'Black'),p1[0],p1[1]-40,1,1)
            kp=back(seg(t,rw+1.6,rw+2.1))
            if kp>0: popin(x,0,-30,kp,lambda:(rrect(x,-80,-34,160,68,34,GRN+(1,),1),blit(x,sprite("+٣٠",40,(255,255,254),b'Black'),0,0,1,1)))
    popin(x,540,700,k,scard)
    ks=back(seg(t,V(4.08),V(4.5)))*(1-seg(t,rw,rw+0.3))
    if ks>0: x.save(); x.translate(740,880); x.rotate(-0.25); x.scale(S_(ks),S_(ks)); rrect(x,-130,-40,260,80,14,RED+(1,),0.92,fill=False,lw=6); blit(x,sprite("لم يُكرَّم",36,(220,50,60),b'Black'),0,0,1,1); x.restore()
    tl(x,["٦٥٪…","ولم","يُكرَّم"],1110,V(1.52),t,size=76,col=GL,cx=540,out=eio(seg(t,rw-0.3,rw)))
    if t>rw-0.1: tl(x,["لكنه","كان","٣٥٪","في","الاختبار","الأول!"],1110,rw,t,size=64,col=IV,key="٣٥٪",keycol=(255,130,130),cx=540)
def s1(x,t):
    colorbg(x,1,t)
    rep=V(12.16); stop=V(15.36)
    # podium
    cx,cy=540,820
    for j,(dx,h,c) in enumerate(((0,260,GOLD),(-230,190,(0.8,0.82,0.88)),(230,140,(0.85,0.55,0.3)))):
        k=eo(seg(t,V(9.6)+0.15*j,V(9.6)+0.15*j+0.5))
        rrect(x,cx+dx-105,cy-h*k,210,h*k,14,c+(1,) if len(c)==3 else c,1)
        if k>0.5: blit(x,sprite(ar([1,2,3][j]),56,(255,255,254),b'Black'),cx+dx,cy-h*k+60,1,1)
        person(x,cx+dx,cy-h*k-60,1.2,[BLU,PUR,GRN][j],eo(seg(t,V(9.8)+0.15*j,V(9.8)+0.15*j+0.4)))
    # repeat badges
    for j,dx in enumerate((0,-230,230)):
        kk=back(seg(t,rep+0.2*j,rep+0.2*j+0.35))
        hh=[260,190,140][j]
        if kk>0: popin(x,cx+dx+60,cy-hh-110,kk,lambda:(circle(x,0,0,34,(1,1,1,1),1),blit(x,mi(0xe040,40,NAVY),0,0,1,1)))
    # others fading
    ko=eo(seg(t,stop,stop+1.0))
    for j in range(7):
        px=150+j*130; py=1010+12*np.sin(t*2+j)*(1-ko)
        c=tuple(lerp(a,b,ko) for a,b in ((1,0.85,0.45),(0.55,0.57,0.65)))
        person(x,px,py,0.8,c,1-0.5*ko)
    tl(x,["نكرّم","الأعلى","درجة","فقط؟"],1290,V(9.28),t,size=70,col=IV,key="الأعلى",keycol=GL)
    caption_seq(x,t,1400,[(12.16,["نفس","الطلبة","كل","مرة"],"نفس"),(15.36,["والباقون","يتوقفون"],"يتوقفون")],size=62)
def s2(x,t):
    colorbg(x,2,t)
    card(x,60,410,960,770,1)
    blit(x,sprite("قِس الفرق… لا الرقم وحده",34,(14,32,80),b'Black'),540,465,1,1)
    for j,(nm,a,b,c) in enumerate((("الطالب (ب)",0.92,0.94,BLU),("الطالب (أ)",0.35,0.65,GRN))):
        cx=[780,300][j]; base=1000
        k1=eo(seg(t,V(19.6)+0.3*j,V(19.6)+0.3*j+0.6)); k2=eo(seg(t,V(20.6)+0.3*j,V(20.6)+0.3*j+0.8))
        for q,(v,kk,col) in enumerate(((a,k1,GRY),(b,k2,c))):
            bx=cx+(70 if q==0 else -70); h=420*v*kk
            rrect(x,bx-55,base-h,110,h,12,col+(1,),1)
            if kk>0.1: blit(x,sprite(pct(v*kk),26,(30,30,60),b'Black'),bx,base-h-22,1,1)
            blit(x,sprite(["السابق","الحالي"][q],22,(90,90,110),b'Black'),bx,base+26,1,1)
        blit(x,sprite(nm,30,(14,32,80),b'Black'),cx,base+75,1,1)
        kd=back(seg(t,V(22.4)+0.2*j,V(22.4)+0.2*j+0.4))
        if kd>0:
            d=int(round((b-a)*100)); col=GRN if d>=20 else (0.5,0.5,0.6)
            popin(x,cx,560,kd,lambda d=d,col=col:(rrect(x,-90,-40,180,80,40,col+(1,),1),blit(x,sprite("+"+ar(d),44,(255,255,254),b'Black'),0,0,1,1)))
    kt=back(seg(t,V(26.08),V(26.5)))
    if kt>0: popin(x,300,660,kt,lambda:(circle(x,0,0,50,LGOLD,1),blit(x,mi(0xe838,56,NAVY),0,0,1,1)))
    tl(x,["قِس","الفرق…","لا","الرقم","وحده"],1290,V(19.28),t,size=66,col=IV,key="الفرق…",keycol=GL)
    caption_seq(x,t,1400,[(22.12,["+٣٠","درجة","=","جهد","حقيقي"],"+٣٠"),(24.56,["يستحق","الاحتفاء"],"الاحتفاء")],size=62)
CATS=[("الأعلى أداءً",0xe838,29.92,GOLD),("الأكثر تقدّمًا",0xe8e5,31.52,GRN),("الأكثر مثابرة",0xe7fd,33.24,PUR)]
def s3(x,t):
    colorbg(x,3,t)
    for i,(nm,ic,w,c) in enumerate(CATS):
        kk=back(seg(t,V(w)-0.1,V(w)+0.4)); cy=520+i*200
        def crd(nm=nm,ic=ic,c=c,i=i):
            rrect(x,-450,-85,900,170,30,(1,1,1,1),1)
            col=c if len(c)==4 else c+(1,)
            circle(x,360,0,62,col,1); blit(x,mi(ic,64,(255,255,254)),360,0,1,1)
            blit(x,sprite(nm,40,(14,32,80),b'Black'),60,-8 if i<2 else -30,1,1)
            if i==2:
                for j,(lab,ic2,w2) in enumerate((("حضور",0xe614,35.28),("واجبات",0xe873,35.92),("تحسّن مستمر",0xe8e5,36.96))):
                    k2=back(seg(t,V(w2),V(w2)+0.35))
                    if k2>0:
                        x.save(); x.translate([180,-20,-250][j],40); x.scale(S_(k2),S_(k2)); rrect(x,-95,-24,190,48,24,(0.93,0.9,1,1),1)
                        blit(x,mi(ic2,26,(110,60,170)),65,0,1,1); blit(x,sprite(lab,20,(80,40,130),b'Black'),-15,0,1,1); x.restore()
        popin(x,540,cy,kk,crd)
        kmd=back(seg(t,V(w)+0.2,V(w)+0.6))
        if kmd>0: popin(x,130,cy-60,kmd,lambda:(circle(x,0,0,34,LGOLD,1),blit(x,mi(0xea23 if False else 0xe8e8,40,NAVY),0,0,1,1)))
    tl(x,["ثلاث","فئات","للتكريم"],1290,V(27.28),t,size=72,col=IV,key="فئات",keycol=GL)
ROWS=[("ط١",88,90),("ط٢",35,65),("ط٣",72,74),("ط٤",50,71),("ط٥",95,94),("ط٦",61,62),("ط٧",40,58),("ط٨",79,80)]
def s4(x,t):
    colorbg(x,4,t)
    fx=V(42.88); fill=V(47.2); srt=V(48.36)
    def draw(x):
        ks=eio(seg(t,srt,srt+1.2))
        order=sorted(range(8),key=lambda i:-(ROWS[i][2]-ROWS[i][1]))
        pos={i:lerp(i,order.index(i),ks) for i in range(8)}
        nfill=int(cl((t-fill)/0.8)*8.99)
        cols=[("الرمز",[None]*8,0.8,(20,20,20)),("السابقة",[None]*8,0.8,(20,20,20)),("الحالية",[None]*8,0.8,(20,20,20)),("التقدّم",[None]*8,1.0,(20,20,20)),("",[None]*8,1.5,(0,0,0))]
        hl={3:((1,0.9,0.5,1),0.6*eo(seg(t,V(41.24),V(41.6))))}
        widths=draw_window(x,t,"تكريم_التقدّم",cols,sel=(3,3,2,2) if fx<t<fill else None,formula="=C2-B2" if t>fx else "",namebox="D2",tabs=[("الدرجات",True,False,1)],hl_cols=hl,
                           cell_fx=((3,2),"=C2-B2") if fx<t<fill else None)
        for i,(c,a,b) in enumerate(ROWS):
            r=2+pos[i]; cyy=WY+R0+(r-0.5)*RH
            for ci,v in enumerate((c,str(a),str(b))):
                cx_,_=cellc(widths,ci,2); blit(x,sprite(v,22,(20,20,20),b'Bold',rtl=(ci==0)),cx_,cyy,1,1)
            if i<nfill or ks>0:
                d=b-a; g=(0,128,0) if d>=10 else ((90,90,90) if d>=0 else (192,0,0))
                if d>=15 and t>srt+1.3: a0,b0=colx(widths,3); x.rectangle(a0+2,cyy-RH/2+2,b0-a0-4,RH-4); rgba((0.78,0.94,0.81,1),1,x); x.fill()
                cx_,_=cellc(widths,3,2); blit(x,sprite(("+" if d>0 else "")+str(d),24,g,b'Black',rtl=False),cx_,cyy,1,1)
        if t>srt+1.3:
            for k in range(3):
                kk=back(seg(t,srt+1.3+0.15*k,srt+1.65+0.15*k)); a0,b0=colx(widths,4)
                if kk>0: x.save(); x.translate((a0+b0)/2,WY+R0+(k+1.5)*RH); x.scale(S_(kk),S_(kk)); circle(x,0,0,22,LGOLD,1); blit(x,sprite(ar(k+1),22,NAVY,b'Black'),0,-1,1,1); x.restore()
        if srt-0.6<t<srt+0.6:
            menu(x,WX+WW-300,WY+180,["فرز من الأكبر للأصغر","فرز من الأصغر للأكبر"],0,eo(seg(t,srt-0.6,srt-0.4))*(1-seg(t,srt+0.3,srt+0.6)))
    screen(x,t,draw,FULL)
    tl(x,["عمود","في","الإكسل"],1290,V(41.24),t,size=72,col=IV,key="الإكسل",keycol=GL)
    caption_seq(x,t,1400,[(42.88,["التقدّم","=","الحالية","−","السابقة"],"التقدّم"),(48.36,["ثم","رتّب","تنازليًا"],"تنازليًا")],size=58)
def s5(x,t):
    colorbg(x,5,t)
    items=[(51.76,"cert"),(53.72,"msg"),(55.72,"board")]
    cur=0
    for i,(w,_) in enumerate(items):
        if t>=V(w)-0.1: cur=i
    for i,(w,kind) in enumerate(items):
        kk=back(seg(t,V(w)-0.1,V(w)+0.4))
        if kk<=0: continue
        fo=1 if i==cur else 0.0
        if i<cur:
            q=eio(seg(t,V(items[i+1][0])-0.2,V(items[i+1][0])+0.4)); cx=lerp(540,[820,540,260][i],q); cy=lerp(760,1110,q); s=lerp(1,0.32,q)
        else: cx,cy,s=540,760,1
        x.save(); x.translate(cx,cy); x.scale(S_(kk)*s,S_(kk)*s)
        if kind=="cert":
            rrect(x,-380,-260,760,520,24,(1,0.98,0.92,1),1); rrect(x,-350,-230,700,460,18,(0.85,0.65,0.2,1),1,fill=False,lw=6)
            blit(x,sprite("شهادة بطل التقدّم",56,(14,32,80),b'Black'),0,-130,1,1)
            blit(x,sprite("تُمنح للطالب (أ) تقديرًا لتقدّمه",30,(90,70,30),b'Bold'),0,-40,1,1)
            blit(x,sprite("من ٣٥٪ إلى ٦٥٪",44,(30,120,70),b'Black'),0,40,1,1)
            circle(x,0,160,60,GOLD if len(GOLD)==4 else GOLD+(1,),1); blit(x,mi(0xe8e5,64,(255,255,254)),0,160,1,1)
        elif kind=="msg":
            rrect(x,-380,-240,760,480,30,(0.93,0.97,0.94,1),1)
            circle(x,-300,-170,40,GRN+(1,),1); blit(x,mi(0xe7fd,44,(255,255,254)),-300,-170,1,1); blit(x,sprite("إلى وليّ الأمر",32,(14,32,80),b'Black'),40,-170,1,1)
            rrect(x,-330,-100,660,290,24,(1,1,1,1),1)
            for j,line in enumerate(["نسعد بإبلاغكم أن ابنكم تقدّم","٣٠ درجة هذا الفصل 🌟","شكرًا لدعمكم المستمر"]):
                reveal(x,line.replace(" 🌟",""),300,-40+j*80,34,cl((t-V(53.9)-0.5*j)/0.6))
        else:
            rrect(x,-400,-260,800,520,20,(0.35,0.22,0.12,1),1); rrect(x,-375,-235,750,470,12,(0.12,0.3,0.22,1),1)
            blit(x,sprite("لوحة شرف التقدّم",48,(255,230,150),b'Black'),0,-170,1,1)
            for j in range(6):
                px=-240+(j%3)*240; py=-40+(j//3)*150; k2=back(seg(t,V(56.4)+0.12*j,V(56.4)+0.12*j+0.35))
                if k2>0: x.save(); x.translate(px,py); x.scale(S_(k2),S_(k2)); rrect(x,-95,-60,190,120,14,(1,1,1,1),1); blit(x,mi(0xe838,40,(230,170,30)),0,-22,1,1); blit(x,sprite("+"+ar([30,21,18,15,12,10][j]),30,(30,120,70),b'Black'),0,30,1,1); x.restore()
        x.restore()
    tl(x,["وكرّم","ببساطة"],1290,V(50.08),t,size=74,col=IV,key="ببساطة",keycol=GL)
    caption_seq(x,t,1400,[(51.76,["شهادة","بطل","التقدّم"],"بطل"),(53.72,["رسالة","لولي","الأمر"],"رسالة"),(55.72,["لوحة","شرف","للتقدّم"],"لوحة")],size=60)
def s6(x,t):
    colorbg(x,6,t)
    # steps with student climbing
    for j in range(5):
        k=eo(seg(t,V(59.3)+0.1*j,V(59.3)+0.1*j+0.4))
        rrect(x,180+j*150,1050-j*110,150,110+j*110,10,(1,1,1,1),0.25+0.1*j*k)
    q=eio(seg(t,V(59.6),V(62.9))); st=q*4.0; j=int(min(st,4)); fr=st-j
    px=255+lerp(j*150,min(j+1,4)*150,fr); py=1050-lerp(j*110,min(j+1,4)*110,fr)-80-40*np.sin(np.pi*fr)
    person(x,px,py,1.5,LGOLD[:3] if len(LGOLD)==4 else LGOLD)
    ke=back(seg(t,V(61.36),V(61.8)))
    if ke>0: popin(x,300,560,ke,lambda:(circle(x,0,0,70,(1,1,1,1),1),blit(x,mi(0xe8f4,76,NAVY),0,0,1,1)))
    kf=back(seg(t,V(62.96),V(63.4)))
    if kf>0: popin(x,820,520,kf,lambda:(circle(x,0,0,70,LGOLD,1),blit(x,mi(0xe153,70,NAVY),0,0,1,1)))
    tl(x,["حين","يرى","تقدّمه"],1290,V(59.24),t,size=74,col=IV,key="تقدّمه",keycol=GL)
    tl(x,["يحاول","من","جديد"],1400,V(62.24),t,size=74,col=GL)
def s7(x,t):
    sky(x,t,warm=0.3); t0=V(64.0); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,700,300,k,t,12)
    kb=back(seg(t,t0-0.2,t0+0.5))
    if kb>0: popin(x,540,700,kb,lambda:(radial(x,0,0,340,GOLD,0.45),circle(x,0,0,140,LGOLD,1),blit(x,mi(0xe8e5,150,NAVY),0,0,1,1)))
    tl(x,["كرّم","التقدّم…"],1080,t0,t,size=80,col=GL,cx=540,out=eio(seg(t,V(65.0),V(65.3))))
    if t>V(65.1): bubble_q(x,t,V(65.2),["من","الطالب","الذي"],["فاجأك","بتقدّمه؟"],V(66.4),V(67.52),"الطالب")
DINGS=[(1.52,1047),(4.08,1047),(6.8,1568),(9.6,1319),(12.16,1047),(15.36,1047),(18.2,1568),(22.4,1760),(26.08,1976),(27.28,1568),(29.92,1175),(31.52,1319),(33.24,1397),(35.28,1568),(35.92,1568),(36.96,1760),(38.96,1568),(42.88,1319),(48.36,1760),(50.08,1568),(51.76,1175),(53.72,1319),(55.72,1397),(59.24,1568),(62.96,1976),(64.0,1760)]
