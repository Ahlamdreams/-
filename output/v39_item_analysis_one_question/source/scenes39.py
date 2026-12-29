OPT=["أ","ب","ج","د"]
RED=(0.88,0.2,0.25); GRN=(0.15,0.62,0.42); BLU=(0.13,0.4,0.8); AMB=(0.95,0.6,0.15); GRY=(0.72,0.74,0.8)
def optbars(x,cx,cy,w,h,vals,k,correct=1,hot=None,lab=True,size=1.0,showpct=True):
    # vertical bars for options أ..د, RTL order (أ at right)
    n=len(vals); bw=w/n*0.62
    for i,v in enumerate(vals):
        bx=cx+w/2-(i+0.5)*w/n; hh=h*v*k
        c=GRN if i==correct else (RED if i==hot else GRY)
        rrect(x,bx-bw/2,cy-hh,bw,max(hh,2),10*size,c+(1,),1)
        if lab: blit(x,sprite(OPT[i],int(34*size),(30,30,60),b'Black'),bx,cy+30*size,1,1)
        if showpct and k>0.05: blit(x,sprite(pct(v*k),int(24*size),(30,30,60),b'Black'),bx,cy-hh-20*size,1,1)
        if i==correct and lab: blit(x,mi(0xe5ca,int(30*size),(30,140,90)),bx,cy+62*size,1,1)
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.3,1.0)); kj=eo(seg(t,V(4.64),V(6.6)))
    if k>0:
        x.save(); x.translate(540,700); x.scale(S_(k),S_(k))
        rrect(x,-330,-260,660,520,30,(1,1,1,1),0.97)
        blit(x,sprite("السؤال ٧",30,(14,32,80),b'Black'),0,-215,1,1)
        vals=[0.06,0.10+0.0*kj,lerp(0.2,0.80,kj),0.04]
        optbars(x,0,150,520,300,vals,1,correct=1,hot=2 if kj>0.3 else None)
        x.restore()
    kp=back(seg(t,V(0),V(0.6)))
    tl(x,["٨٠٪","من","الطلبة","أخطؤوا"],1110,0,t,size=78,col=GL,cx=540,key="٨٠٪",keycol=(255,120,120))
    tl(x,["واختاروا","الخاطئة","نفسها!"],1230,V(4.64),t,size=66,col=IV,cx=540,out=eio(seg(t,V(7.5),V(7.75))))
    if t>V(7.6): tl(x,["هل","هي","صدفة؟"],1230,V(7.76),t,size=84,col=GL,cx=540)
def s1(x,t):
    colorbg(x,1,t)
    zq=V(12.4); z=eio(seg(t,zq,zq+1.4))
    for i in range(12):
        r,c=i//3,i%3; cx0=[790,540,290][c]; cy0=480+r*175
        kk=back(seg(t,V(9.5)+0.05*i,V(9.5)+0.05*i+0.35))
        if kk<=0: continue
        sel=(i==6)
        cx=lerp(cx0,540,z) if sel else cx0; cy=lerp(cy0,800,z) if sel else cy0; s=S_(kk)*(lerp(1,2.6,z) if sel else 1)
        al=1 if sel else 1-0.75*z
        x.save(); x.translate(cx,cy); x.scale(s,s)
        rrect(x,-105,-70,210,140,20,(1,1,1,1),al); blit(x,sprite("س"+ar(i+1),30,(14,32,80),b'Black'),0,-30,1,al)
        for j in range(4): circle(x,-60+j*40,25,11,(GRN if j==1 else GRY)+(1,),al)
        x.restore()
    if z>0.9:
        blit(x,mi(0xe8b6,110,(255,255,254)),760,650,1,eo(seg(t,zq+1.3,zq+1.7)))
    tl(x,["تحليل","المفردة"],1290,V(10.48),t,size=80,col=IV,key="المفردة",keycol=GL)
    tl(x,["أن","تنظر","إلى","كل","سؤال","وحده"],1410,V(12.16),t,size=56,col=IV,key="وحده",keycol=GL)
PV=[0.92,0.81,0.34,0.67,0.95,0.58,0.28,0.73,0.62,0.88]
def ptag(p):
    if p>=0.9: return ("سهل جدًا",BLU,21.8)
    if p<0.4: return ("صعب",RED,20.96)
    if p<0.6: return ("يحتاج مراجعة",AMB,23.16)
    return (None,GRN,99)
def s2(x,t):
    colorbg(x,2,t)
    card(x,60,410,960,770,1)
    blit(x,sprite("نسبة الإجابة الصحيحة لكل سؤال",30,(14,32,80),b'Black'),540,458,1,1)
    blit(x,sprite("بيانات افتراضية",18,(140,140,160),b'Bold'),540,492,1,1)
    for i,p in enumerate(PV):
        yy=545+i*60; k=eo(seg(t,V(16.6)+0.08*i,V(16.6)+0.08*i+0.7))
        blit(x,sprite("س"+ar(i+1),24,(40,40,70),b'Black'),950,yy,1,1)
        rrect(x,330,yy-17,570,34,17,(0.92,0.93,0.96,1),1)
        nm,c,w=ptag(p); on=t>V(w)
        col=c if on else (0.55,0.6,0.75)
        L_=570*p*k; rrect(x,900-L_,yy-17,L_,34,17,col+(1,),1)
        if k>0.05: blit(x,sprite(pct(p*k),20,(30,30,60),b'Black'),900-L_-36,yy,1,1)
        if nm and on:
            kk=back(seg(t,V(w),V(w)+0.35))
            popin(x,195,yy,kk,lambda nm=nm,c=c:(rrect(x,-110,-22,220,44,22,c+(1,),1),blit(x,sprite(nm,20,(255,255,254),b'Black'),0,0,1,1)))
    tl(x,["نسبة","الإجابة","الصحيحة"],1290,V(16.48),t,size=70,col=IV,key="الصحيحة",keycol=GL)
    for j,(nm,w,c) in enumerate((("الصعب",20.96,RED),("السهل جدًا",21.8,BLU),("يحتاج مراجعة",23.16,AMB))):
        kk=back(seg(t,V(w),V(w)+0.35)); chip(x,[810,540,270][j],1400,nm,kk,bg=c+(1,),fg=(255,255,254),size=30)
def s3(x,t):
    colorbg(x,3,t)
    jump=V(32.48); mis=V(37.88)
    card(x,60,410,960,770,1)
    blit(x,sprite("السؤال ٣: توزيع إجابات الطلبة",30,(14,32,80),b'Black'),540,460,1,1)
    ks=[eo(seg(t,V(w),V(w)+0.5)) for w in (29.24,29.92,30.56,31.2)]
    kj=eo(seg(t,jump,jump+0.8))
    vals=[0.12,0.34,lerp(0.18,0.46,kj),0.08]
    n=4; w=760; cx=540; cy=980; bw=w/n*0.6
    for i,v in enumerate(vals):
        bx=cx+w/2-(i+0.5)*w/n; hh=400*v*ks[i]
        c=GRN if i==1 else (RED if (i==2 and kj>0.2) else GRY)
        rrect(x,bx-bw/2,cy-hh,bw,max(hh,2),14,c+(1,),1)
        if ks[i]>0.05: blit(x,sprite(pct(v*ks[i]),28,(30,30,60),b'Black'),bx,cy-hh-26,1,1)
        blit(x,sprite(OPT[i],40,(30,30,60),b'Black'),bx,cy+40,1,1)
        if i==1: blit(x,sprite("الصحيح",20,(30,140,90),b'Black'),bx,cy+84,1,ks[i])
    if kj>0.5:
        bx=cx+w/2-2.5*w/n; p=1+0.1*np.sin(t*8)
        circle(x,bx,cy-400*vals[2]-30,64*p,RED+(1,),0.9,fill=False,lw=6)
    km=back(seg(t,mis,mis+0.4))
    if km>0: popin(x,540,560,km,lambda:(rrect(x,-250,-40,500,80,40,RED+(1,),1),blit(x,mi(0xe002,40,(255,255,254)),200,0,1,1),blit(x,sprite("مفهوم خاطئ مشترك",30,(255,255,254),b'Black'),-20,0,1,1)))
    tl(x,["انظر","إلى","توزيع","البدائل"],1290,V(27.0),t,size=70,col=IV,key="البدائل",keycol=GL)
    caption_seq(x,t,1400,[(32.08,["بديل","خاطئ","قفز؟"],"قفز؟"),(35.04,["ليس","خطأً","عشوائيًا"],"عشوائيًا"),(37.44,["بل","مفهوم","خاطئ","مشترك"],"مفهوم")])
PAT=[("تخمين أو سؤال غامض",44.08,[0.26,0.24,0.27,0.23],None,AMB),("مفهوم يحتاج تصحيحًا",50.64,[0.08,0.30,0.55,0.07],2,RED),("مشكلة في صياغة السؤال",56.2,None,None,(0.55,0.25,0.75))]
def s4(x,t):
    colorbg(x,4,t)
    for i,(nm,w,vals,hot,c) in enumerate(PAT):
        kk=back(seg(t,V(w)-0.1,V(w)+0.4))
        if kk<=0: continue
        cy=520+i*235; active=(i==2 or t<V(PAT[i+1][1]))
        def draw_card(i=i,nm=nm,vals=vals,hot=hot,c=c,active=active):
            rrect(x,-470,-105,940,210,26,(1,1,1,1),1 if active else 0.85)
            if active: rrect(x,-470,-105,940,210,26,c+(1,),1,fill=False,lw=5)
            circle(x,410,-60,30,c+(1,),1); blit(x,sprite(ar(i+1),30,(255,255,254),b'Black'),410,-62,1,1)
            fit(x,nm,32,(14,32,80),420,170,0,1)
            if vals: optbars(x,-230,60,360,130,vals,eo(seg(t,V(w),V(w)+0.8)),correct=1,hot=hot,lab=True,size=0.55,showpct=False)
            else:
                ko=eo(seg(t,V(56.2),V(57.0))); kw=eo(seg(t,V(58.2),V(59.0)))
                for j,(lab,v,col,kx) in enumerate((("المتفوقون",0.35,RED,ko),("الأضعف",0.70,GRN,kw))):
                    yy=-40+j*70; blit(x,sprite(lab,22,(40,40,70),b'Black'),-60,yy,1,1)
                    L_=250*v*kx; rrect(x,-130-L_,yy-16,L_,32,14,col+(1,),1)
                    if kx>0.1: blit(x,sprite(pct(v*kx),18,(30,30,60),b'Black'),-160-L_,yy,1,1)
        popin(x,540,cy,kk,draw_card)
    if t<V(44.0): tl(x,["ثلاثة","أنماط","تقرؤها"],1290,V(40.96),t,size=72,col=IV,key="أنماط",keycol=GL,out=eio(seg(t,V(43.7),V(44.0))))
    else: caption_seq(x,t,1290,[(44.08,["إجابات","موزّعة","=","تخمين"],"تخمين"),(50.64,["بديل","مسيطر","=","مفهوم","خاطئ"],"مسيطر"),(56.2,["المتفوقون","أخطؤوا؟"],"أخطؤوا؟"),(60.04,["المشكلة","في","الصياغة"],"الصياغة")],size=64)
def s5(x,t):
    colorbg(x,5,t)
    tm=V(65.2); bk=V(68.8)
    kt=back(seg(t,tm,tm+0.5))
    def timer():
        radial(x,0,0,220,GOLD,0.45); circle(x,0,0,160,(1,1,1,1),1)
        e=cl((t-tm)/((bk-tm)+1.5)); x.new_path(); x.arc(0,0,140,-1.5708,-1.5708+6.2832*e); x.set_line_width(22); rgba(GRN+(1,),1,x); x.stroke()
        blit(x,sprite("١٠",80,(14,32,80),b'Black'),0,-15,1,1); blit(x,sprite("دقائق",28,(60,60,90),b'Black'),0,55,1,1)
    popin(x,lerp(540,760,eio(seg(t,bk-0.3,bk+0.4))),720,kt,timer)
    kc=back(seg(t,V(65.68),V(66.1)))
    if kc>0 and t<bk: popin(x,540,960,kc*(1-seg(t,bk-0.3,bk)),lambda:(rrect(x,-260,-40,520,80,40,LGOLD,1),blit(x,sprite("حصة تصحيح مفاهيم",30,NAVY,b'Black'),0,0,1,1)))
    kb=back(seg(t,bk,bk+0.5))
    def bank():
        rrect(x,-200,-230,400,460,26,(1,1,1,1),1); blit(x,sprite("بنك الأسئلة",28,(14,32,80),b'Black'),0,-190,1,1)
        for j in range(4):
            yy=-120+j*85; hot=(j==1)
            rrect(x,-170,yy-32,340,64,14,(1,0.93,0.8,1) if hot else (0.95,0.96,0.98,1),1)
            blit(x,sprite("س"+ar([2,3,7,9][j]),24,(40,40,70),b'Black'),130,yy,1,1)
            if hot:
                q=cl((t-V(69.36))/1.6); rrect(x,-120,yy-8,180*q,16,8,(0.95,0.6,0.15,1),1)
                blit(x,mi(0xe3c9,36,(200,110,20)),-150,yy,1,1)
            else: rrect(x,-120,yy-8,180,16,8,(0.82,0.85,0.9,1),1)
    popin(x,300,720,kb,bank)
    tl(x,["والإجراء؟"],1290,V(63.92),t,size=80,col=GL)
    caption_seq(x,t,1400,[(65.2,["تصحيح","مفاهيم","في","١٠","دقائق"],"١٠"),(68.8,["ثم","أعد","صياغة","السؤال"],"صياغة")],size=60)
PL9=[("أنت خبير قياس وتقويم تربوي.",73.4,75.0),("صمّم لي قالب إكسل لتحليل المفردات،",75.12,77.68),("واقترح أسبابًا محتملة للخطأ في كل سؤال.",77.76,81.04),("الطلبة برموز فقط، دون أسماء.",81.2,83.3)]
def s6(x,t):
    colorbg(x,6,t)
    def draw(x):
        ai_frame(x)
        box=WY+180
        rrect(x,WX+30,box,WW-60,400,26,(1,1,1,1),1); rrect(x,WX+30,box,WW-60,400,26,(0.43,0.31,0.9,1),1,fill=False,lw=3)
        for i,(s,a,b) in enumerate(PL9): reveal(x,s,WX+WW-70,box+70+i*85,32,cl((t-V(a))/(V(b)-V(a))),col=(30,30,60) if i<3 else (180,30,40))
        circle(x,WX+80,box+360,26,(0.43,0.31,0.9,1),1); blit(x,mi(0xe163,26,(255,255,254)),WX+80,box+360,1,1)
        kf=back(seg(t,V(76.0),V(76.5)))
        if kf>0:
            x.save(); x.translate(WX+WW/2+220,WY+680); x.scale(S_(kf),S_(kf)); rrect(x,-140,-70,280,140,18,(1,1,1,1),1); rrect(x,-140,-70,280,140,18,GRID,1,fill=False,lw=2)
            rrect(x,40,-45,80,90,12,XG,1); blit(x,sprite("xlsx",22,(255,255,254),b'Black',rtl=False),80,0,1,1); blit(x,sprite("تحليل المفردات",22,(14,32,80),b'Black'),-50,0,1,1); x.restore()
        ks=back(seg(t,V(81.2),V(81.7)))
        if ks>0:
            x.save(); x.translate(WX+WW/2-220,WY+680); x.scale(S_(ks),S_(ks)); circle(x,0,0,70,GRN+(1,),1); blit(x,mi(0xe32a,76,(255,255,254)),0,0,1,1); x.restore()
    screen(x,t,draw,FULL)
    tl(x,["اطلب","من","الذكاء","الاصطناعي"],1290,V(72.96),t,size=64,col=IV,key="الذكاء",keycol=GL)
    caption_seq(x,t,1400,[(75.12,["قالب","تحليل","المفردات"],"المفردات"),(78.12,["وأسبابًا","محتملة","للخطأ"],"للخطأ"),(81.2,["دون","أسماء","الطلبة"],"دون")],size=58)
def s7(x,t):
    sky(x,t,warm=0.3); t0=V(83.56); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,700,300,k,t,12)
    qa=V(88.84); out=eio(seg(t,qa-0.3,qa))
    kb=back(seg(t,t0-0.2,t0+0.5))
    if kb>0:
        x.save(); x.translate(540,700); x.scale(S_(kb)*(1-out*0.0),S_(kb)); radial(x,0,0,340,GOLD,0.45)
        rrect(x,-150,-120,300,240,26,(1,1,1,1),1-out); blit(x,sprite("س٧",64,(14,32,80),b'Black'),0,-30,1,1-out)
        for j in range(4): circle(x,-90+j*60,60,15,(GRN if j==1 else (RED if j==2 else GRY))+(1,),1-out)
        kg=back(seg(t,V(86.32),V(86.8)))
        if kg>0: x.save(); x.translate(200,-140); x.scale(S_(kg),S_(kg)); circle(x,0,0,62,LGOLD,1-out); blit(x,mi(0xe8b6,70,NAVY),0,0,1,1-out); x.restore()
        x.restore()
    tl(x,["السؤال","الواحد…"],1180,t0,t,size=82,col=GL,out=out,cx=540)
    tl(x,["يكشف","ما","لا","تكشفه","الدرجة"],1300,V(85.28),t,size=64,col=IV,key="الدرجة",keycol=GL,out=out,cx=540)
    if t>qa-0.2: bubble_q(x,t,qa,["ما","السؤال","الذي"],["فاجأتك","نتيجته؟"],V(91.24),V(92.24),"السؤال")
DINGS=[(0,1047),(5.84,1047),(8.28,1568),(10.48,1568),(12.4,1760),(16.48,1568),(20.96,1175),(21.8,1319),(23.16,1397),(27.0,1568),(29.24,1175),(29.92,1319),(30.56,1397),(31.2,1568),(32.48,1047),(37.88,1760),(40.96,1568),(44.08,1175),(50.64,1047),(56.2,1397),(60.64,1760),(63.92,1568),(65.2,1319),(68.8,1568),(72.08,1568),(76.0,1760),(81.2,1976),(83.56,1568),(86.32,1760),(88.84,1976)]
