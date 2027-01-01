RED=(0.88,0.2,0.25); GRN=(0.15,0.62,0.42); BLU=(0.13,0.4,0.8); GRY=(0.72,0.74,0.8)
KC=[(GRN,"نُبقي",0xe86c),(RED,"نوقف",0xe14b),(BLU,"نبدأ",0xe153)]
def minichart(x,kind,t,k):
    rrect(x,-150,-110,300,220,22,(1,1,1,1),1)
    if kind==0:
        for j,h in enumerate((0.4,0.7,0.55,0.9)):
            hh=140*h*eo(cl(k*1.5-j*0.15)); rrect(x,-110+j*60,80-hh,40,hh,6,(0.2+0.2*j/3,0.45,0.85,1),1)
    elif kind==1:
        circle(x,0,0,80,(0.95,0.6,0.15,1),1); x.move_to(0,0); x.arc(0,0,80,-1.57,-1.57+4.4*eo(k)); x.close_path(); x.set_source_rgba(0.13,0.4,0.8,1); x.fill()
    else:
        pts=[(-110,60),(-50,10),(10,30),(60,-30),(110,-60)]; n=max(2,int(2+3*eo(k)))
        poly(x,pts[:n],GRN+(1,),1,fill=False,lw=8,close=False)
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    fade=1-eio(seg(t,V(4.0),V(4.6)))
    for j,(cx,cy,w) in enumerate(((330,620,0.48),(760,560,1.68),(560,900,2.8))):
        k=back(seg(t,V(w)-0.2,V(w)+0.3))
        if k>0 and fade>0:
            x.save(); x.translate(cx,cy); x.rotate([-0.1,0.08,-0.04][j]); x.scale(S_(k)*0.9,S_(k)*0.9); x.push_group(); minichart(x,j,t,seg(t,V(w),V(w)+1.2)); x.pop_group_to_source(); x.paint_with_alpha(fade); x.restore()
    kq=back(seg(t,V(4.0),V(4.5)))
    if kq>0: popin(x,540,720,kq*(1-0.0),lambda:(radial(x,0,0,260,GOLD,0.35),circle(x,0,0,150,LGOLD,1),blit(x,sprite("؟",200,(14,32,80),b'Black'),0,10,1,1)))
    tl(x,["حللنا","النتائج…","وصنعنا","الرسوم"],1110,V(0.0),t,size=64,col=IV,cx=540,out=eio(seg(t,V(3.9),V(4.2))))
    if t>V(4.0): tl(x,["ثم","ماذا؟"],1110,V(4.0),t,size=84,col=GL,cx=540,out=eio(seg(t,V(5.0),V(5.3))))
    if t>V(5.1):
        tl(x,["تحليل","بلا","قرار"],1060,V(5.2),t,size=66,col=IV,key="قرار",keycol=(255,140,140),cx=540)
        tl(x,["=","أرقام","جميلة","فقط!"],1160,V(7.28),t,size=66,col=GL,cx=540)
def s1(x,t):
    colorbg(x,1,t)
    for i,(c,nm,ic) in enumerate(KC):
        k=back(seg(t,V(12.0)+0.25*i,V(12.0)+0.25*i+0.45)); cx=[810,540,270][i]
        def crd(c=c,nm=nm,ic=ic):
            rrect(x,-120,-160,240,320,30,(1,1,1,1),1); circle(x,0,-50,62,c+(1,),1); blit(x,mi(ic,70,(255,255,254)),0,-50,1,1)
            blit(x,sprite(nm,48,(14,32,80),b'Black'),0,80,1,1)
        popin(x,cx,760+14*np.sin(t*2+i),k,crd)
    kd=back(seg(t,V(9.44),V(9.9)))
    if kd>0: popin(x,540,480,kd,lambda:(rrect(x,-230,-44,460,88,44,(1,1,1,1),0.95),blit(x,mi(0xe24b,44,NAVY),170,0,1,1),blit(x,sprite("بيانات الفصل الأول",32,(14,32,80),b'Black'),-30,0,1,1)))
    tl(x,["من","بيانات","الفصل","الأول…"],1290,V(9.44),t,size=66,col=IV)
    tl(x,["٣","قرارات","فقط"],1400,V(11.44),t,size=80,col=GL,key="٣",keycol=(255,255,255))
def badge(x,i,t,w):
    c,nm,ic=KC[i]; k=back(seg(t,V(w)-0.1,V(w)+0.4))
    if k>0: popin(x,540,450,k,lambda:(rrect(x,-180,-55,360,110,55,(1,1,1,1),1),circle(x,120,0,40,c+(1,),1),blit(x,mi(ic,48,(255,255,254)),120,0,1,1),blit(x,sprite(nm,52,tuple(int(v*255) for v in c),b'Black'),-30,0,1,1)))
def s2(x,t):
    colorbg(x,2,t); badge(x,0,t,15.68)
    card(x,90,560,900,560,1)
    base=1020; v0,v1=0.62,0.73
    k1=eo(seg(t,V(18.32),V(18.9))); k2=eo(seg(t,V(18.88),V(20.0)))
    for q,(v,kk,col) in enumerate(((v0,k1,GRY),(v1,k2,GRN))):
        bx=[700,480][q]; h=380*v*kk; rrect(x,bx-70,base-h,140,h,14,col+(1,),1)
        if kk>0.1: blit(x,sprite(pct(v*kk),30,(30,30,60),b'Black'),bx,base-h-26,1,1)
        blit(x,sprite(["قبل","بعد"][q],26,(90,90,110),b'Black'),bx,base+32,1,1)
    ks=back(seg(t,V(20.96),V(21.4)))
    if ks>0: popin(x,590,640,ks,lambda:(rrect(x,-140,-34,280,68,34,(0.95,0.75,0.2,1),1),blit(x,sprite("استراتيجية ناجحة",26,(14,32,80),b'Black'),0,0,1,1)))
    kp=back(seg(t,V(19.52),V(19.9)))
    if kp>0: popin(x,300,760,kp,lambda:(rrect(x,-80,-40,160,80,40,GRN+(1,),1),blit(x,sprite("+١٠٪",40,(255,255,254),b'Black'),0,0,1,1)))
    kc=eio(seg(t,V(22.96),V(23.9)))
    if kc>0:
        for j in range(3):
            px=lerp(480,[250,540,830][j],kc); py=lerp(900,1200,kc)
            rrect(x,px-60,py-40,120,80,14,GRN+(1,),0.9*kc); blit(x,mi(0xe86c,40,(255,255,254)),px,py,1,kc)
    tl(x,["نُبقي","ما","نجح","بالدليل"],1290,V(15.68),t,size=70,col=IV,key="بالدليل",keycol=GL)
    caption_seq(x,t,1400,[(18.32,["ارتفعت","١٠٪","بعد","استراتيجية"],"١٠٪"),(22.96,["نعمّمها"],"نعمّمها")],size=62)
def s3(x,t):
    colorbg(x,3,t); badge(x,1,t,25.44)
    card(x,90,560,900,560,1)
    # hourglass drain
    k=seg(t,V(26.48),V(28.8))
    cx,cy=300,820
    poly(x,[(cx-80,cy-130),(cx+80,cy-130),(cx,cy),(cx+80,cy+130),(cx-80,cy+130),(cx,cy)],(0.3,0.3,0.4,1),1,fill=False,lw=6,close=True)
    top=1-k; poly(x,[(cx-80*top,cy-130*top),(cx+80*top,cy-130*top),(cx,cy)],(0.95,0.7,0.2,1),1)
    poly(x,[(cx-80*k,cy+130-130*k+0*k),(cx+80*k,cy+130-130*k),(cx+80,cy+130),(cx-80,cy+130)],(0.95,0.7,0.2,1),1) if k>0 else None
    # flat chart
    kl=eo(seg(t,V(28.88),V(30.8)))
    x0,x1,yy=480,900,820
    poly(x,[(x0,yy+120),(x1,yy+120)],(0.7,0.72,0.8,1),1,fill=False,lw=3,close=False)
    if kl>0: poly(x,[(x0,yy+10),(lerp(x0,x1,kl),yy+10+4*np.sin(kl*12))],(0.5,0.5,0.6,1),1,fill=False,lw=8,close=False)
    if kl>0.3: blit(x,sprite("حصص تقوية: لا تغيّر",28,(90,90,110),b'Black'),690,yy-60,1,cl((kl-0.3)*3))
    kst=back(seg(t,V(32.0),V(32.4)))*(1-eio(seg(t,V(33.44),V(33.9))))
    if kst>0: popin(x,690,820,kst,lambda:(circle(x,0,0,110,RED+(1,),1),blit(x,sprite("توقّف",44,(255,255,254),b'Black'),0,0,1,1)))
    kw=back(seg(t,V(33.44),V(33.9)))
    if kw>0: popin(x,690,820,kw,lambda:(circle(x,0,0,110,(0.95,0.7,0.2,1),1),blit(x,mi(0xe8d4,110,(14,32,80)),0,0,1,1)))
    tl(x,["نوقف","ما","استهلك","الوقت"],1290,V(25.44),t,size=70,col=IV,key="نوقف",keycol=GL)
    caption_seq(x,t,1400,[(28.88,["بلا","أثر"],"أثر"),(32.0,["نوقفها…"],"نوقفها…"),(33.04,["أو","نغيّر","طريقتها"],"نغيّر")],size=62)
def s4(x,t):
    colorbg(x,4,t); badge(x,2,t,36.4)
    card(x,90,560,900,560,1)
    cls=["خامس ١","خامس ٢","سادس ١","سادس ٢"]; sk=["القراءة","الكتابة","المحادثة"]
    vals=[[0.72,0.48,0.66],[0.68,0.5,0.7],[0.75,0.45,0.62],[0.7,0.52,0.69]]
    gx,gy,cw,ch=300,690,150,80
    for j,s in enumerate(sk):
        k=eo(seg(t,V(37.2)+0.1*j,V(37.2)+0.1*j+0.4)); blit(x,sprite(s,24,(14,32,80),b'Black'),gx+j*cw+cw/2+200-200,gy-50,1,k)
    for i,c in enumerate(cls):
        blit(x,sprite(c,24,(14,32,80),b'Black'),gx+3*cw+80,gy+i*ch+ch/2,1,eo(seg(t,V(37.2)+0.1*i,V(37.6)+0.1*i)))
        for j in range(3):
            k=eo(seg(t,V(37.5)+0.05*(i*3+j),V(37.9)+0.05*(i*3+j))); v=vals[i][j]
            hl=j==1 and t>V(40.24)
            col=(0.96,0.75,0.75) if hl else ((0.8,0.93,0.82) if v>=0.6 else (1,0.92,0.7))
            rrect(x,gx+j*cw+6,gy+i*ch+6,cw-12,ch-12,10,col+(1,),k)
            blit(x,sprite(pct(v),26,(200,40,50) if hl else (40,40,60),b'Black'),gx+j*cw+cw/2,gy+i*ch+ch/2,1,k)
    kr=eo(seg(t,V(40.24),V(41.0)))
    if kr>0: rrect(x,gx+cw+2,gy-8,cw-4,4*ch+16,14,RED+(1,),kr,fill=False,lw=6)
    kp=back(seg(t,V(43.12),V(43.6)))
    if kp>0: popin(x,540,1080,kp,lambda:(rrect(x,-200,-44,400,88,44,BLU+(1,),1),blit(x,mi(0xe153,40,(255,255,254)),150,0,1,1),blit(x,sprite("خطة مركّزة",34,(255,255,254),b'Black'),-20,0,1,1)))
    tl(x,["نبدأ","بفجوة","لم","نعالجها"],1290,V(36.4),t,size=70,col=IV,key="بفجوة",keycol=GL)
    caption_seq(x,t,1400,[(40.24,["مهارة","ضعيفة","في","أكثر","من","صف"],"ضعيفة"),(43.12,["نبدأ","بخطة","مركّزة"],"مركّزة")],size=58)
def s5(x,t):
    colorbg(x,5,t)
    X0,W=80,920; cw=W/3
    for i,(c,nm,ic) in enumerate(KC):
        w=[49.84,50.8,51.68][i]; k=back(seg(t,V(w)-0.1,V(w)+0.35)); cx=X0+W-cw*(i+0.5)
        if k<=0: continue
        x.save(); x.translate(cx,470); x.scale(S_(k),S_(k)); rrect(x,-cw/2+8,-50,cw-16,100,20,c+(1,),1); blit(x,sprite(nm,42,(255,255,254),b'Black'),0,0,1,1); x.restore()
        kb=eo(seg(t,V(w)+0.2,V(w)+0.7)); rrect(x,cx-cw/2+8,540,cw-16,560*kb,20,(1,1,1,1),0.95*kb)
    # decision card in each column
    for i,(c,nm,ic) in enumerate(KC):
        kd=back(seg(t,V(53.92)+0.15*i,V(53.92)+0.15*i+0.4)); cx=X0+W-cw*(i+0.5)
        if kd>0:
            x.save(); x.translate(cx,640); x.scale(S_(kd),S_(kd)); rrect(x,-cw/2+24,-50,cw-48,100,16,tuple(0.85+0.15*v for v in c)+(1,),1)
            blit(x,sprite("قرار واحد",28,tuple(int(v*200) for v in c),b'Black'),0,0,1,1); x.restore()
        for j,(lab,icn,wc) in enumerate((("دليل",0xe24b,55.92),("مسؤول",0xe7fd,56.56),("موعد",0xe8b5,57.6))):
            kc=back(seg(t,V(wc)+0.08*i,V(wc)+0.08*i+0.35))
            if kc>0:
                x.save(); x.translate(cx,780+j*110); x.scale(S_(kc),S_(kc)); rrect(x,-cw/2+30,-38,cw-60,76,38,(0.94,0.95,0.98,1),1)
                blit(x,mi(icn,34,(14,32,80)),cw/2-70,0,1,1); blit(x,sprite(lab,28,(14,32,80),b'Black'),-15,0,1,1); x.restore()
    tl(x,["جدول","من","٣","أعمدة"],1290,V(47.44),t,size=70,col=IV,key="٣",keycol=GL)
    caption_seq(x,t,1400,[(52.64,["في","كل","عمود","قرار","واحد"],"واحد"),(55.28,["دليل","•","مسؤول","•","موعد"],"مسؤول")],size=58)
def s6(x,t):
    colorbg(x,6,t)
    # 10 papers stack (left) fading, 3 checked (right)
    kp=eo(seg(t,V(62.96),V(63.6)))
    for j in range(10):
        k=back(seg(t,V(63.68)+0.05*j,V(63.68)+0.05*j+0.3))
        if k>0:
            px=280+((j%3)-1)*40+8*np.sin(j); py=820-j*22
            x.save(); x.translate(px,py); x.rotate(0.15*np.sin(j*1.7)); a=1-0.6*eio(seg(t,V(64.48),V(65.6)))
            rrect(x,-110,-70,220,140,10,(1,1,1,1),a); [rrect(x,-80,-40+q*25,160,8,4,(0.8,0.82,0.88,1),a) for q in range(4)]; x.restore()
    if t>V(63.68): blit(x,sprite("١٠ على الورق",36,(255,255,254),b'Black'),280,1040,1,eo(seg(t,V(63.68),V(64.2))))
    for j in range(3):
        k=back(seg(t,V(60.72)+0.25*j,V(60.72)+0.25*j+0.4))
        if k>0:
            c=KC[j][0]; x.save(); x.translate(800,620+j*150); x.scale(S_(k),S_(k)); rrect(x,-150,-55,300,110,22,(1,1,1,1),1)
            circle(x,95,0,36,c+(1,),1); kk=eo(seg(t,V(62.08)+0.15*j,V(62.08)+0.15*j+0.3)); blit(x,mi(0xe5ca,44,(255,255,254)),95,0,1,kk)
            blit(x,sprite(KC[j][1],36,(14,32,80),b'Black'),-30,0,1,1); x.restore()
    if t>V(62.08): blit(x,sprite("٣ تُنفَّذ",36,(255,230,150),b'Black'),800,1080,1,eo(seg(t,V(62.08),V(62.6))))
    kv=back(seg(t,V(62.96),V(63.4)))
    if kv>0: popin(x,540,440,kv,lambda:(circle(x,0,0,50,LGOLD,1),blit(x,sprite(">",50,(14,32,80),b'Black',rtl=False),0,0,1,1)))
    tl(x,["القاعدة","الذهبية"],1290,V(58.8),t,size=74,col=GL)
    caption_seq(x,t,1400,[(60.72,["٣","قرارات","تُنفَّذ"],"تُنفَّذ"),(62.96,["أفضل","من","١٠","على","الورق"],"١٠")],size=62)
def s7(x,t):
    sky(x,t,warm=0.3); t0=V(66.24)
    sparkles(x,540,700,300,eo(seg(t,t0-0.3,t0+0.6)),t,12)
    for i,(c,nm,ic) in enumerate(KC):
        k=back(seg(t,t0-0.2+0.15*i,t0+0.3+0.15*i))
        if k>0: popin(x,[800,540,280][i],700,k,lambda c=c,ic=ic:(radial(x,0,0,150,c+(1,),0.3),circle(x,0,0,90,c+(1,),1),blit(x,mi(ic,90,(255,255,254)),0,0,1,1)))
    tl(x,["دليل","•","مسؤول","•","موعد"],1020,t0,t,size=60,col=GL,cx=540,out=eio(seg(t,V(67.3),V(67.6))))
    if t>V(67.4): bubble_q(x,t,V(67.52),["ما","الشيء","الذي"],["ستوقفه","هذا","الفصل؟"],V(68.8),V(69.76),"ستوقفه")
DINGS=[(0.48,1047),(1.68,1175),(2.8,1319),(4.0,1568),(7.28,1319),(9.44,1175),(11.44,1568),(12.0,1047),(12.25,1175),(12.5,1319),(15.68,1568),(19.52,1760),(20.96,1319),(22.96,1976),(25.44,1568),(32.0,880),(33.44,1319),(36.4,1568),(40.24,1047),(43.12,1760),(49.84,1175),(50.8,1319),(51.68,1397),(53.92,1568),(55.92,1175),(56.56,1319),(57.6,1397),(58.8,1568),(62.08,1976),(62.96,1760),(66.24,1568)]
