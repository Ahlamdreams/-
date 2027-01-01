GRN=(0.15,0.62,0.42); BLU=(0.13,0.4,0.8); RED=(0.88,0.2,0.25); PUR=(0.55,0.25,0.75); ORG=(0.95,0.55,0.15)
def person(x,cx,cy,s,c,a=1):
    if a<=0: return
    x.save(); x.translate(cx,cy); x.scale(s,s); circle(x,0,-38,24,c+(1,),a); rrect(x,-34,-8,68,60,30,c+(1,),a); x.restore()
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    cx,cy=540,720; k=eo(seg(t,V(0.48),V(2.2)))
    radial(x,cx,cy,380*k+1,LGOLD if len(LGOLD)==4 else LGOLD+(1,),0.5*k)
    rrect(x,cx-150,cy-240,300,480,12,(0.98,0.86,0.45,1),1)
    # door leaf opening (perspective)
    w=300*(1-0.75*k)
    poly(x,[(cx-150,cy-240),(cx-150+w,cy-240+40*k),(cx-150+w,cy+240-40*k),(cx-150,cy+240)],(0.55,0.32,0.18,1),1)
    if w>60: circle(x,cx-150+w-30,cy,10,(0.95,0.8,0.3,1),1)
    kp=eo(seg(t,V(3.6),V(4.6))); person(x,cx+40,cy+120,2.2,(0.14,0.13,0.35),kp)
    kq=back(seg(t,V(4.8),V(5.3)))*(1-seg(t,V(5.76),V(6.0)))
    if kq>0: popin(x,cx+150,cy-40,kq,lambda:(circle(x,0,0,56,(1,1,1,1),1),blit(x,sprite("؟",70,(14,32,80),b'Black'),0,6,1,1)))
    ky=back(seg(t,V(5.76),V(6.2)))
    if ky>0: popin(x,cx+150,cy-40,ky,lambda:(circle(x,0,0,56,GRN+(1,),1),blit(x,mi(0xe5ca,70,(255,255,254)),0,0,1,1)))
    tl(x,["فُتح","باب","الترشّح","للوظائف","الإشرافية"],1110,V(0.0),t,size=56,col=IV,key="الترشّح",keycol=GL,cx=540,out=eio(seg(t,V(3.5),V(3.8))))
    if t>V(3.6): tl(x,["أنا؟","نعم…","أنت!"],1110,V(4.8),t,size=88,col=GL,cx=540)
ITEMS=[("خبرتك في الميدان",0xe8f9,7.44,BLU),("أفكارك",0xe90f,9.12,ORG),("مواقفك مع الطلبة والزملاء",0xe7ef,10.28,PUR)]
def s1(x,t):
    colorbg(x,1,t)
    # jar meter
    cx,cy=540,830
    rrect(x,cx-150,cy-230,300,460,40,(1,1,1,1),0.25); rrect(x,cx-150,cy-230,300,460,40,(1,1,1,1),1,fill=False,lw=6)
    lvl=sum(eo(seg(t,V(w)+0.2,V(w)+0.9)) for _,_,w,_ in ITEMS)/3
    h=440*lvl
    if h>2: rrect(x,cx-140,cy+220-h,280,h,32,(0.98,0.8,0.3,1),1)
    for i,(nm,ic,w,c) in enumerate(ITEMS):
        k=back(seg(t,V(w)-0.1,V(w)+0.35)); fly=eio(seg(t,V(w)+0.2,V(w)+0.9))
        if k<=0 or fly>=1: continue
        sx=[250,830,250][i]; sy=[520,620,760][i]
        px=lerp(sx,cx,fly); py=lerp(sy,cy+100-100*i,fly); s=S_(k)*(1-0.6*fly)
        x.save(); x.translate(px,py); x.scale(s,s); rrect(x,-170,-48,340,96,48,(1,1,1,1),1); circle(x,120,0,36,c+(1,),1); blit(x,mi(ic,40,(255,255,254)),120,0,1,1)
        blit(x,sprite(nm,26 if len(nm)>12 else 32,(14,32,80),b'Black'),-30,0,1,1); x.restore()
    kr=back(seg(t,V(13.68),V(14.1)))
    if kr>0: popin(x,cx,cy,kr,lambda:(rrect(x,-110,-50,220,100,50,NAVY if len(NAVY)==4 else tuple(v/255 for v in NAVY)+(1,),1),blit(x,sprite("رصيد",48,(255,230,150),b'Black'),0,0,1,1)))
    tl(x,["خبرتك","وأفكارك","ومواقفك…"],1290,V(7.44),t,size=66,col=IV,out=eio(seg(t,V(14.4),V(14.7))))
    if t>V(14.5):
        tl(x,["الفرصة","لا","تنتظر","الكامل…"],1290,V(14.64),t,size=62,col=IV,key="الكامل…",keycol=(255,160,160))
        tl(x,["بل","المستعد"],1400,V(17.48),t,size=80,col=GL)
FILES=[("إعلان الوظيفة وشروطها",0xe873,21.76,RED,"اقرأه سطرًا سطرًا"),("الوصف الوظيفي",0xe8f9,26.24,BLU,"ما المهام المتوقعة منك؟"),
       ("الأدلة والأطر التربوية",0xe865,30.32,PUR,"المعتمدة في مجال وظيفتك"),("رؤية عُمان ٢٠٤٠",0xe80b,35.04,GRN,"ومحور التعليم فيها"),("المستجدات التربوية",0xe8e5,39.44,ORG,"المبادرات والمشاريع الحالية")]
def filecard(x,i,t,k):
    nm,ic,w,c,sub=FILES[i]
    rrect(x,-330,-260,660,520,30,(1,1,1,1),1); rrect(x,-330,-260,660,110,30,c+(1,),1); x.rectangle(-330,-180,660,30); rgba(c+(1,),1,x); x.fill()
    circle(x,250,-205,40,(1,1,1,1),1); blit(x,mi(ic,48,tuple(int(v*255) for v in c)),250,-205,1,1)
    blit(x,sprite(nm,40 if len(nm)<18 else 34,(255,255,254),b'Black'),-30,-205,1,1)
    for q in range(5):
        kk=cl((t-V(w)-0.4-0.25*q)/0.4)
        rrect(x,-270,-100+q*60,540,22,11,(0.88,0.9,0.95,1),1)
        if i==0 and kk>0: rrect(x,270-540*kk,-100+q*60,540*kk,22,11,(1,0.85,0.35,1),1)
        elif kk>0: rrect(x,270-540*kk*[1,.8,.9,.7,.6][q],-100+q*60,540*kk*[1,.8,.9,.7,.6][q],22,11,c+(1,),0.35)
    blit(x,sprite(sub,32,tuple(int(v*200) for v in c),b'Black'),0,215,1,cl((t-V(w)-1.2)/0.5))
def files_scene(x,t,rng):
    cur=None
    for i in rng:
        if t>=V(FILES[i][2])-0.2: cur=i
    done=[i for i in range(5) if t>=V(FILES[i][2])-0.2 and i!=cur]
    # done files small chips row
    for j,i in enumerate(done):
        c=FILES[i][3]; px=870-j*190; k=1
        circle(x,px,1130,44,c+(1,),1); blit(x,mi(0xe5ca,50,(255,255,254)),px,1130,1,1)
    if cur is not None:
        k=back(seg(t,V(FILES[cur][2])-0.2,V(FILES[cur][2])+0.35))
        x.save(); x.translate(540,760); x.rotate(0.06*(1-k)); x.scale(S_(k)*0.95,S_(k)*0.95); filecard(x,cur,t,k); x.restore()
def s2(x,t):
    colorbg(x,2,t)
    kb=back(seg(t,V(19.44),V(19.9)))*(1-eio(seg(t,V(21.5),V(21.9))))
    if kb>0: popin(x,540,780,kb,lambda:(rrect(x,-230,-150,460,320,40,(0.55,0.32,0.18,1),1),rrect(x,-90,-210,180,80,30,(0.55,0.32,0.18,1),1,fill=False,lw=18),rrect(x,-230,-40,460,20,6,(0.4,0.22,0.12,1),1),circle(x,0,-30,26,(0.98,0.8,0.3,1),1)))
    files_scene(x,t,range(0,2))
    tl(x,["جهّز","حقيبة","استعدادك"],1290,V(19.44),t,size=70,col=IV,key="حقيبة",keycol=GL)
def s3(x,t):
    colorbg(x,3,t); files_scene(x,t,range(2,5))
    tl(x,["ملفات","تحتاج","أن","تقرأها"],1290,V(30.32),t,size=66,col=IV,key="تقرأها",keycol=GL)
def s4(x,t):
    colorbg(x,4,t)
    # memorize vs connect
    km=back(seg(t,V(46.48),V(46.9))); kx=eo(seg(t,V(48.32),V(48.7)))
    if km>0:
        x.save(); x.translate(540,560); x.scale(S_(km),S_(km)); rrect(x,-200,-70,400,140,30,(1,1,1,1),1-0.4*kx); blit(x,sprite("تقرأ لتحفظ",40,(120,120,140),b'Black'),0,0,1,1)
        if kx>0: poly(x,[(-190,0),(-190+380*kx,0)],RED+(1,),1,fill=False,lw=10,close=False)
        x.restore()
    kc=eo(seg(t,V(49.12),V(50.2)))
    if kc>0:
        a=(300,860); b=(780,860)
        circle(x,*a,80,(1,1,1,1),1); blit(x,mi(0xe865,80,(110,60,170)),*a,1,1); blit(x,sprite("ما قرأته",28,(255,255,254),b'Black'),a[0],a[1]+115,1,1)
        kk=eo(seg(t,V(50.24),V(51.2)))
        circle(x,*b,80,(1,1,1,1),kk); blit(x,mi(0xe80c,80,(30,120,70)),*b,1,kk); blit(x,sprite("الميدان",28,(255,255,254),b'Black'),b[0],b[1]+115,1,kk)
        px=lerp(a[0]+80,b[0]-80,kc)
        for q in range(8):
            xx=a[0]+80+(px-a[0]-80)*q/7; circle(x,xx,860+10*np.sin(q+t*4),8,(1,0.85,0.35,1),1)
        if kk>0.9: popin(x,540,760,back(seg(t,V(51.2),V(51.6))),lambda:(circle(x,0,0,44,LGOLD,1),blit(x,mi(0xe157,52,(14,32,80)),0,0,1,1)))
    tl(x,["نصيحة","ذهبية"],1290,V(44.56),t,size=74,col=GL)
    caption_seq(x,t,1400,[(46.48,["لا","تقرأ","لتحفظ…"],"لتحفظ…"),(48.32,["بل","اقرأ","لتربط"],"لتربط"),(50.24,["كيف","أطبّقه","في","الميدان؟"],"الميدان؟")],size=60)
def s5(x,t):
    colorbg(x,5,t)
    cx,cy=540,760; k=eo(seg(t,V(53.44),V(55.0)))
    x.set_line_width(36); x.arc(cx,cy,180,0,2*np.pi); rgba((1,1,1,1),0.3,x); x.stroke()
    x.arc(cx,cy,180,-np.pi/2,-np.pi/2+2*np.pi*0.7*k); rgba((1,0.85,0.35,1),1,x); x.stroke()
    blit(x,sprite(ar(int(70*k))+"٪" if k>0 else "",80,(255,255,254),b'Black'),cx,cy,1,1)
    ks=eio(seg(t,V(55.92),V(57.5)))
    if ks>0:
        for j in range(3): rrect(x,300+j*160,1110-j*50,160,60+j*50,8,(1,1,1,1),0.5)
        st=ks*2; jj=int(min(st,2)); fr=st-jj
        px=380+lerp(jj*160,min(jj+1,2)*160,fr); py=1110-lerp(jj*50,min(jj+1,2)*50,fr)-70-30*np.sin(np.pi*fr)
        person(x,px,py,1.3,(1,0.85,0.35))
    tl(x,["لست","جاهزًا","١٠٠٪؟"],1290,V(52.64),t,size=70,col=IV,key="١٠٠٪؟",keycol=GL)
    caption_seq(x,t,1400,[(55.52,["خطوة","واحدة","اليوم…","تجعلك","أقرب"],"أقرب")],size=60)
def s6(x,t):
    colorbg(x,6,t)
    k=back(seg(t,V(59.68),V(60.1)))
    if k>0: popin(x,540,700,k,lambda:(rrect(x,-180,-180,360,360,40,(1,1,1,1),1),rrect(x,-180,-180,360,100,40,RED+(1,),1),x.rectangle(-180,-110,360,30),rgba(RED+(1,),1,x),x.fill(),blit(x,sprite("اليوم",48,(255,255,254),b'Black'),0,-130,1,1),blit(x,mi(0xe865,140,(14,32,80)),0,50,1,1)))
    kc=back(seg(t,V(61.48),V(61.9)))
    if kc>0: popin(x,720,560,kc,lambda:(circle(x,0,0,60,GRN+(1,),1),blit(x,mi(0xe5ca,70,(255,255,254)),0,0,1,1)))
    tl(x,["ابدأ","القراءة","اليوم…"],1290,V(59.68),t,size=70,col=IV,key="اليوم…",keycol=GL)
    tl(x,["وترشّح","بثقة"],1400,V(61.48),t,size=84,col=GL)
def s7(x,t):
    sky(x,t,warm=0.3); t0=V(62.96)
    sparkles(x,540,700,300,eo(seg(t,t0-0.3,t0+0.6)),t,14)
    kb=back(seg(t,t0-0.2,t0+0.5))
    if kb>0: popin(x,540,700,kb,lambda:(radial(x,0,0,340,GOLD,0.45),circle(x,0,0,140,LGOLD,1),blit(x,mi(0xe153,130,NAVY),0,0,1,1)))
    bubble_q(x,t,V(63.32),["اكتب","لنا","في","التعليقات:"],["أنا","جاهز!"],V(64.84),V(65.2),"جاهز!")
DINGS=[(0.48,1047),(3.6,1175),(4.8,1319),(6.52,1568),(7.44,1175),(9.12,1319),(10.28,1397),(13.68,1760),(17.48,1568),(19.44,1175),(21.76,1319),(26.24,1397),(30.32,1568),(35.04,1760),(39.44,1976),(44.56,1568),(48.32,880),(50.24,1319),(51.2,1760),(55.92,1397),(59.68,1568),(61.48,1976),(62.96,1760)]
