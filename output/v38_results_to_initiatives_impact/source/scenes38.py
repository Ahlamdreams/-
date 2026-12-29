STEPN=["التشخيص","التجويد","الإجراءات","الانتشار","الأثر"]
STEPT=[11.6,22.56,41.08,50.64,66.32]
def progress(x,t):
    a=eo(seg(t,SC[1]-0.2,SC[1]+0.4))*(1-eio(seg(t,SC[6]-0.1,SC[6]+0.4)))
    if a<=0: return
    poly(x,[(220,325),(860,325)],(1,1,1,1),0.3*a,fill=False,lw=4,close=False)
    for i,nm in enumerate(STEPN):
        cx=860-i*160; st=V(STEPT[i]); on=t>=st; k=seg(t,st,st+0.5)
        circle(x,cx,325,25 if on else 21,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,sprite(ar(i+1),24,NAVY,b'Black'),cx,322,1,a)
        if on: pop_ring(x,cx,325,38,k,a)
        blit(x,sprite(nm,20,(255,255,254),b'Bold'),cx,362,1,a*(1 if on else 0.6))
def side_cmds(x,t): progress(x,t)
def caption_seq(x,t,y,items,size=58):
    for i,(w,words,key) in enumerate(items):
        nxt=V(items[i+1][0]) if i+1<len(items) else 1e9
        if V(w)-0.15<=t<nxt:
            tl(x,words,y,V(w),t,size=size,col=IV,key=key,keycol=GL,out=eio(seg(t,nxt-0.3,nxt)) if nxt<1e8 else 0)
def card(x,x0,y0,w,h,a=1,r=30,col=(1,1,1,1)):
    if a<=0: return
    rrect(x,x0+6,y0+12,w,h,r,(0,0,0,1),0.15*a); rrect(x,x0,y0,w,h,r,col,a)
def fit(x,txt,size,col,maxw,cx,cy,a=1,wt=b'Black'):
    if a<=0: return
    sp=sprite(txt,size,col,wt); s=min(1,maxw/max(1,sp['adv'])); blit(x,sp,cx,cy,s,a)
def popin(x,cx,cy,k,fn):
    if k<=0: return
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k)); fn(); x.restore()
def C(c): return tuple(v/255 for v in c)+(1,)
# ---------- scenes ----------
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    def paper():
        radial(x,0,0,230,GOLD,0.35)
        rrect(x,-120,-150,240,300,22,(1,1,1,1),1); rrect(x,-120,-150,240,50,22,(0.13,0.4,0.8,1),1); x.rectangle(-120,-120,240,20); rgba((0.13,0.4,0.8,1),1,x); x.fill()
        for r in range(4): rrect(x,-85,-70+r*50,130,16,8,(0.82,0.86,0.92,1),1); circle(x,70,-62+r*50,13,(0.15,0.68,0.45,1) if r!=2 else (0.88,0.2,0.25,1),1)
    k=back(seg(t,0.3,1.1)); sh=eio(seg(t,V(3.72),V(4.6)))
    popin(x,lerp(540,330,sh),700,k,paper)
    kb=back(seg(t,V(4.16),V(4.8)))
    if kb>0:
        poly(x,[(470,700),(610,700)],(1,1,1,1),0.6*kb,fill=False,lw=6,close=False)
        popin(x,760,700,kb,lambda:(radial(x,0,0,200,GOLD,0.5),circle(x,0,0,110,LGOLD,1),blit(x,mi(0xe153,120,NAVY),0,0,1,1)))
    o=eio(seg(t,V(5.7),V(6.0)))
    for j,(w,ic) in enumerate(((7.6,0xe0f0),(9.4,0xe8e5))):
        kk=back(seg(t,V(w),V(w)+0.4))
        if kk>0: popin(x,[330,760][j],930,kk,lambda ic=ic:(circle(x,0,0,58,(1,1,1,1),0.95),blit(x,mi(ic,64,NAVY),0,0,1,1)))
    tl(x,["تحليل","النتائج"],1110,0,t,size=84,col=GL,cx=540,out=o)
    if t<V(3.7): tl(x,["ليس","نهاية","الاختبار…"],1240,V(1.52),t,size=66,col=IV,cx=540,out=eio(seg(t,V(3.4),V(3.7))))
    elif t<V(5.9): tl(x,["بل","بداية","القرار"],1240,V(3.72),t,size=76,col=IV,key="القرار",keycol=GL,cx=540,out=o)
    else:
        tl(x,["كيف","تحوّله","إلى","مبادرات","أجود"],1160,V(5.92),t,size=62,col=IV,key="أجود",keycol=GL,cx=540)
        tl(x,["وأثر","يُقاس؟"],1280,V(9.4),t,size=80,col=GL,cx=540)
SK=["حل المسائل","الحساب","القياس","الهندسة","تمثيل البيانات"]
HM=[[52,58,41,55,60],[74,78,62,80,76],[70,72,58,75,71],[66,71,48,69,73],[81,77,64,79,83]]
def s1(x,t):
    colorbg(x,1,t)
    gap=V(16.24); sk=V(17.64); fc=V(18.96); grp=V(19.76)
    card(x,60,410,960,770,1)
    blit(x,sprite("خريطة الإتقان: المهارة × الفصل",30,(14,32,80),b'Black'),540,458,1,1)
    blit(x,sprite("بيانات افتراضية",18,(140,140,160),b'Bold'),540,494,1,1)
    gx0=860; cw=136; rh=82; y0=540
    for c in range(5): blit(x,sprite("فصل "+ar(c+1),22,(60,60,90),b'Black'),gx0-90-c*cw-cw/2+20,y0+10,1,1)
    for r in range(5):
        yy=y0+40+r*rh+rh/2; fit(x,SK[r],24,(30,30,60),190,gx0+40,yy,1)
        for c in range(5):
            v=HM[r][c]; k=cl((t-V(12.8)-0.04*(r*5+c))/0.3); j=jidx(v/100)
            cx=gx0-90-c*cw-cw/2+20
            rrect(x,cx-60,yy-34,120,68,12,JC[j][0],k); 
            if k>0: blit(x,sprite(ar(v)+"٪",24,JC[j][1],b'Black'),cx,yy,1,k)
    hl_r=eo(seg(t,sk,sk+0.3)); hl_c=eo(seg(t,fc,fc+0.3))
    if hl_r>0: rrect(x,cx_:=gx0-90-4*cw-cw/2+20-70,y0+40+0*rh+4,(gx0+140)-cx_,rh-8,14,(0.88,0.2,0.25,1),hl_r,fill=False,lw=5)
    if hl_c>0:
        cx=gx0-90-2*cw-cw/2+20; rrect(x,cx-66,y0+40,132,5*rh,14,(0.88,0.2,0.25,1),hl_c,fill=False,lw=5)
    if gap<t<sk+0.3:
        cx=gx0-90-2*cw-cw/2+20; yy=y0+40+rh/2; p=1+0.12*np.sin(t*9)
        circle(x,cx,yy,50*p,(0.88,0.2,0.25,1),0.9,fill=False,lw=6)
    # magnifier
    if t>V(12.8):
        px,py=path(t,[(V(12.8),900,1000),(gap-0.1,gx0-90-2*cw-cw/2+60,y0+40+rh/2+30),(sk,gx0+40,y0+40+rh/2+30),(fc,gx0-90-2*cw-cw/2+40,y0+40+3*rh),(grp,700,1110)])
        circle(x,px,py,34,(1,1,1,1),0.0); blit(x,mi(0xe8b6,72,NAVY),px,py,1,0.9)
    kg=eo(seg(t,grp,grp+0.5))
    if kg>0:
        y=1080; L=[("متقدّم",0.30,(0.15,0.62,0.42)),("متوسط",0.42,(0.13,0.4,0.8)),("يحتاج دعمًا",0.28,(0.88,0.35,0.2))]; px=960
        for i,(nm,f,c) in enumerate(L):
            w=760*f*kg; rrect(x,px-w,y-34,w,68,12,c+(1,),1)
            if kg>0.9: fit(x,nm+" "+ar(int(f*100))+"٪",22,(255,255,254),w-10,px-w/2,y,1)
            px-=w+6
        if t>grp+0.6: rrect(x,px+6,y-40,210*kg+6+0,80,14,(0.88,0.2,0.25,1),0.9*(0.6+0.4*np.sin(t*7)),fill=False,lw=5) if False else rrect(x,190,y-42,215,84,16,(0.88,0.2,0.25,1),0.9,fill=False,lw=5)
    tl(x,["اقرأ","النتائج","قراءة","تشخيصية"],1290,V(12.76),t,size=64,col=IV,key="تشخيصية",keycol=GL)
    for j,(nm,w) in enumerate((("أين الفجوة؟",16.24),("أي مهارة؟",17.64),("أي فصل؟",18.96),("أي فئة؟",19.76))):
        kk=back(seg(t,V(w),V(w)+0.35)); chip(x,[850,620,400,180][j] if False else [840,610,390,185][j],1400,nm,kk,bg=LGOLD,fg=NAVY,size=30)
def s2(x,t):
    colorbg(x,2,t)
    q=V(26.88); mk=V(29.2); ex=V(33.04); now=V(37.44); tg=V(39.16)
    card(x,60,410,960,770,1)
    rrect(x,100,440,880,90,20,(0.93,0.95,1,1),1); circle(x,920,485,34,(0.43,0.31,0.9,1),1); blit(x,mi(0xe0f0,40,(255,255,254)),920,485,1,1)
    blit(x,sprite("المبادرة: نادي حل المسائل",32,(14,32,80),b'Black'),620,485,1,1)
    # vague goal
    st=eio(seg(t,mk,mk+0.4))
    rrect(x,100,560,880,100,20,(1,0.93,0.93,1) if st>0 else (0.97,0.97,0.97,1),1)
    blit(x,sprite("الهدف: تحسين مستوى الطلبة",32,(90,90,110),b'Bold'),560,610,1,1-0.5*st)
    if st>0: poly(x,[(220,612),(220+680*st,612)],(0.88,0.2,0.25,1),1,fill=False,lw=6,close=False); blit(x,mi(0xe14c,44,(200,40,50)),150,610,1,st)
    kq=back(seg(t,q,q+0.4))
    if kq>0 and t<mk+0.3: popin(x,860,700,kq*(1-seg(t,mk,mk+0.3)),lambda:(rrect(x,-130,-36,260,72,36,(0.88,0.2,0.25,1),1),blit(x,sprite("هل تستهدف الفجوة؟",22,(255,255,254),b'Black'),0,0,1,1)))
    # SMART chips
    for j,(nm,w) in enumerate((("محدّد",30.24),("قابل للقياس",31.12),("مرتبط بالفجوة",31.9))):
        kk=back(seg(t,V(w),V(w)+0.35))*(1-seg(t,ex-0.2,ex))
        chip(x,[820,560,280][j],740,nm,kk,bg=(0.15,0.62,0.42,1),fg=(255,255,254),size=30,ic=0xe5ca)
    ke=eo(seg(t,ex,ex+0.4))
    if ke>0:
        rrect(x,100,690,880,150,20,(0.9,0.97,0.92,1),ke); rrect(x,100,690,880,150,20,(0.15,0.62,0.42,1),ke,fill=False,lw=3)
        reveal(x,"الهدف: رفع نسبة الإتقان في مهارة حل المسائل",940,740,28,cl((t-V(34.0))/(V(37.2)-V(34.0))),col=(20,80,50))
        reveal(x,"من ٥٥٪ إلى ٧٠٪ خلال فصل دراسي",940,795,28,cl((t-V(37.3))/(V(40.6)-V(37.3))),col=(20,80,50))
    kb=eo(seg(t,now,now+0.8))
    if t>now-0.3:
        y=960; x0,x1=140,940
        rrect(x,x0,y-26,x1-x0,52,26,(0.9,0.91,0.94,1),1)
        w=(x1-x0)*0.55*kb; rrect(x,x1-w,y-26,w,52,26,(0.9,0.55,0.2,1),1)
        blit(x,sprite("الآن "+pct(0.55*kb),26,(160,80,10),b'Black'),x1-w,y+60,1,1)
        kt=back(seg(t,tg,tg+0.4))
        if kt>0:
            fx=x1-(x1-x0)*0.70
            popin(x,fx,y-70,kt,lambda:(blit(x,mi(0xe153,64,(30,110,60)),0,0,1,1)))
            blit(x,sprite("الهدف ٧٠٪",26,(30,110,60),b'Black'),fx,y+60,1,kt)
            pd=x1-w; poly(x,[(pd-10,y),(fx+16,y)],(0.15,0.62,0.42,1),kt,fill=False,lw=6,close=False)
            for j in range(3): circle(x,lerp(pd,fx,((t*0.8+j/3)%1)),y,8,(1,1,1,1),kt)
    tl(x,["جوّد","مبادرتك","بالبيانات"],1290,V(22.56),t,size=68,col=IV,key="مبادرتك",keycol=GL)
    caption_seq(x,t,1400,[(26.88,["هل","تستهدف","الفجوة؟"],"الفجوة؟"),(29.2,["هدف","محدّد","وقابل","للقياس"],"محدّد"),(33.04,["مثال:","من","٥٥٪","إلى","٧٠٪"],"٧٠٪")])
ACT=[["حصص دعم لحل المسائل","معلم المادة","أسبوعيًا","نسبة الإتقان"],["أوراق عمل متدرّجة","فريق المادة","كل أسبوعين","اختبار قصير"],["تعلّم بالأقران","المعلم والطلبة","مستمر","عدد المستفيدين"]]
AH=[("الإجراء",0xe873,44.72),("المسؤول",0xe7fd,46.0),("الموعد",0xe916,47.36),("مؤشر المتابعة",0xe8e5,48.2)]
def s3(x,t):
    colorbg(x,3,t)
    card(x,60,410,960,770,1)
    blit(x,sprite("خطة الإجراءات",32,(14,32,80),b'Black'),540,462,1,1)
    W_=[320,210,170,200]; right=990; y0=520
    xs=[]; r_=right
    for w in W_: xs.append((r_-w,r_)); r_-=w+6
    for c,(nm,ic,w) in enumerate(AH):
        a,b=xs[c]; on=t>V(w)-0.1; k=eo(seg(t,V(w)-0.1,V(w)+0.3))
        rrect(x,a,y0,b-a,80,14,(0.12,0.16,0.35,1) if not on else (0.95,0.62,0.12,1),1)
        blit(x,mi(ic,30,(255,255,254)),b-30,y0+40,1,1); fit(x,nm,24,(255,255,254),b-a-70,(a+b)/2-15,y0+40,1)
        if on and t<V(w)+1.2: rrect(x,a-4,y0-4,b-a+8,80+3*150+30,18,(0.95,0.62,0.12,1),1-seg(t,V(w)+0.8,V(w)+1.2),fill=False,lw=5)
        for r in range(3):
            yy=y0+100+r*150; kr=back(seg(t,V(w)+0.12*r,V(w)+0.12*r+0.35))
            rrect(x,a,yy,b-a,130,14,(0.96,0.97,0.99,1),1)
            if kr>0:
                x.save(); x.translate((a+b)/2,yy+65); x.scale(S_(kr),S_(kr)); fit(x,ACT[r][c],24 if c else 26,(20,30,70),b-a-24,0,0,1,b'Bold' if c else b'Black'); x.restore()
    tl(x,["حوّل","المبادرة","إلى","إجراءات"],1290,V(41.08),t,size=66,col=IV,key="إجراءات",keycol=GL)
    for j,(nm,w) in enumerate((("ماذا؟",44.72),("من؟",46.0),("متى؟",47.36),("المؤشر؟",48.2))):
        kk=back(seg(t,V(w),V(w)+0.35)); chip(x,[840,610,390,185][j],1400,nm,kk,bg=LGOLD,fg=NAVY,size=32)
def s4(x,t):
    colorbg(x,4,t)
    one=V(53.6); pil=V(56.48); sc=V(59.6); st=V(60.44); sch=V(61.4); sh=V(62.48)
    cx,cy=540,770
    RINGS=[("الصف",210,sc),("المرحلة",320,st),("المدرسة",420,sch)]
    for nm,rr,w in RINGS[::-1]:
        k=eo(seg(t,w,w+0.7))
        if k<=0: continue
        circle(x,cx,cy,rr*k,(1,1,1,1),0.10); circle(x,cx,cy,rr*k,(1,1,1,1),0.6,fill=False,lw=4)
        rng=np.random.default_rng(int(rr))
        for j in range(int(rr/14)):
            a_=rng.uniform(0,6.283)+t*0.15; d=rng.uniform(rr-100,rr-20)*k
            circle(x,cx+d*np.cos(a_),cy+d*np.sin(a_),9,(1,0.85,0.45,1),0.9*k)
        popin(x,cx,cy-rr*k+2,back(seg(t,w+0.2,w+0.6)),lambda nm=nm:(rrect(x,-80,-28,160,56,28,LGOLD,1),blit(x,sprite(nm,26,NAVY,b'Black'),0,0,1,1)))
    k1=back(seg(t,V(52.4),V(52.9)))
    def core():
        radial(x,0,0,170,GOLD,0.5); circle(x,0,0,95,(1,1,1,1),1); blit(x,mi(0xe80c,70,(0.13*255,0.4*255,0.8*255) if False else (33,102,204)),0,-16,1,1)
        blit(x,sprite("فصل واحد",24,NAVY,b'Black'),0,46,1,1)
    popin(x,cx,cy,k1,core)
    kp=back(seg(t,pil,pil+0.4))*(1-seg(t,sc-0.2,sc))
    if kp>0: popin(x,cx+120,cy-90,kp,lambda:(rrect(x,-90,-30,180,60,30,(0.15,0.62,0.42,1),1),blit(x,sprite("تجربة صغيرة",22,(255,255,254),b'Black'),0,0,1,1)))
    ks=eo(seg(t,sh,sh+0.6))
    if ks>0:
        pts=[(cx+420*np.cos(a),cy+400*np.sin(a)) for a in (-2.5,-0.64,0.64,2.5)]
        for i,(px,py) in enumerate(pts):
            for (qx,qy) in pts[i+1:]: poly(x,[(px,py),(qx,qy)],(1,1,1,1),0.35*ks,fill=False,lw=3,close=False)
        for i,(px,py) in enumerate(pts):
            popin(x,px,py,back(seg(t,sh+0.12*i,sh+0.12*i+0.4)),lambda:(circle(x,0,0,52,(1,1,1,1),1),blit(x,mi(0xe7fd,56,NAVY),0,0,1,1)))
        popin(x,cx,cy-120 if False else cy,back(seg(t,sh+0.5,sh+0.9)),lambda:(circle(x,0,0,60,LGOLD,1),blit(x,mi(0xe80d,64,NAVY),0,0,1,1)))
    tl(x,["ركّز","على","الانتشار"],1290,V(50.64),t,size=72,col=IV,key="الانتشار",keycol=GL)
    caption_seq(x,t,1400,[(53.6,["لا","تتركها","في","فصل","واحد"],"واحد"),(56.48,["ابدأ","صغيرًا","ثم","وسّع"],"وسّع"),(62.48,["وشارك","الممارسات","الناجحة"],"الناجحة")])
def s5(x,t):
    colorbg(x,5,t)
    cmp_=V(68.64); up=V(70.88); gp=V(72.56); lv=V(74.16)
    card(x,60,410,960,770,1)
    blit(x,sprite("قياس الأثر: قبل وبعد",30,(14,32,80),b'Black'),540,455,1,1)
    blit(x,sprite("بيانات افتراضية",18,(140,140,160),b'Bold'),540,488,1,1)
    kb=eo(seg(t,cmp_,cmp_+0.9)); base=780
    for j,(nm,v,c) in enumerate((("قبل",0.55,(0.6,0.62,0.7)),("بعد",0.72,(0.15,0.62,0.42)))):
        bx=[800,600][j]; h=250*v*kb*(1 if j==0 else eo(seg(t,cmp_+0.5,cmp_+1.4)))
        rrect(x,bx-65,base-h,130,h,14,c+(1,),1)
        if h>5: blit(x,sprite(pct(v*h/(250*v)),30,(30,30,30),b'Black'),bx,base-h-26,1,1)
        blit(x,sprite(nm,26,(60,60,90),b'Black'),bx,base+28,1,1)
    ku=back(seg(t,up,up+0.4))
    if ku>0: popin(x,360,620,ku,lambda:(circle(x,0,0,80,(0.15,0.62,0.42,1),1),blit(x,mi(0xe5d8,50,(255,255,254)),0,-24,1,1),blit(x,sprite("+١٧٪",34,(255,255,254),b'Black'),0,22,1,1)))
    # gap meter
    kg=eo(seg(t,gp,gp+1.0)); y=880
    if t>gp-0.2:
        blit(x,sprite("الفجوة بين الفصل ٣ والمتوسط",22,(60,60,90),b'Black'),780,y,1,1)
        gw=lerp(260,90,kg); x1=560; rrect(x,x1-gw,y-18,gw,36,18,(0.88,0.2,0.25,1) if kg<0.6 else (0.95,0.6,0.15,1),1)
        blit(x,sprite(ar(int(round(lerp(14,5,kg))))+" نقاط",24,(160,40,40),b'Black'),x1-gw-70,y,1,1)
    # levels
    if t>lv-0.2:
        kl=eo(seg(t,lv,lv+1.2)); yb=990
        for row,(lab,ff) in enumerate((("قبل",(0.40,0.40,0.20)),("بعد",(0.22,0.46,0.32)))):
            if row==1 and kl<=0: continue
            yy=yb+row*80; px=900
            fr=ff if row==0 else tuple(lerp(a,b,kl) for a,b in zip((0.40,0.40,0.20),ff))
            blit(x,sprite(lab,22,(60,60,90),b'Black'),950,yy,1,1)
            for f,c in zip(fr,((0.88,0.35,0.2),(0.13,0.4,0.8),(0.15,0.62,0.42))):
                w=740*f; rrect(x,px-w,yy-28,w,56,10,c+(1,),1)
                if w>70: blit(x,sprite(pct(f),20,(255,255,254),b'Black'),px-w/2,yy,1,1)
                px-=w+4
        kc=back(seg(t,lv+1.0,lv+1.4))
        if kc>0: popin(x,540,1135,kc,lambda:(rrect(x,-260,-28,520,56,28,LGOLD,1),blit(x,sprite("١٢ طالبًا انتقلوا لمستوى أعلى",24,NAVY,b'Black'),0,0,1,1)))
    tl(x,["قس","الأثر:","قبل","وبعد"],1290,V(66.32),t,size=70,col=IV,key="الأثر:",keycol=GL)
    caption_seq(x,t,1400,[(70.72,["هل","ارتفعت","النسبة؟"],"ارتفعت"),(72.4,["هل","تقلّصت","الفجوة؟"],"تقلّصت"),(74.16,["كم","طالبًا","ارتفع","مستواه؟"],"ارتفع")])
CYC=[("تحليل",0xe8b6,80.44),("تجويد",0xe0f0,81.24),("إجراء",0xe873,82.44),("انتشار",0xe80d,83.12),("أثر",0xe8e5,84.2)]
def s6(x,t):
    colorbg(x,6,t)
    cx,cy,rr=540,780,290; rot=0.12*(t-V(78))
    kc=back(seg(t,V(77.9),V(78.5)))
    popin(x,cx,cy,kc,lambda:(radial(x,0,0,200,GOLD,0.45),circle(x,0,0,110,(1,1,1,1),1),blit(x,mi(0xe873,64,NAVY),0,-20,1,1),blit(x,sprite("وثّق",28,NAVY,b'Black'),0,42,1,1)))
    kr=eo(seg(t,V(78.88),V(79.8)))
    if kr>0:
        x.new_path(); x.arc(cx,cy,rr,-1.5708,-1.5708+6.2832*kr); x.set_line_width(10); rgba((1,1,1,1),0.5,x); x.stroke()
    for i,(nm,ic,w) in enumerate(CYC):
        a=-1.5708+i*6.2832/5+rot*0; px=cx+rr*np.cos(a); py=cy+rr*np.sin(a)
        kk=back(seg(t,V(w)-0.1,V(w)+0.35))
        if kk<=0: continue
        on=t<V(CYC[i+1][2]) if i<4 else True
        def nd(nm=nm,ic=ic,on=on):
            circle(x,0,0,82,LGOLD if on else (1,1,1,1),1); blit(x,mi(ic,46,NAVY),0,-18,1,1); blit(x,sprite(nm,24,NAVY,b'Black'),0,34,1,1)
        popin(x,px,py,kk,nd)
        if i<4 or t>V(84.6):
            a2=a+6.2832/5*0.5; ax=cx+rr*np.cos(a2); ay=cy+rr*np.sin(a2)
            x.save(); x.translate(ax,ay); x.rotate(a2+1.5708); blit(x,mi(0xe5cc,44,(255,255,254)),0,0,1,kk); x.restore()
    tl(x,["وثّق…","وأعد","الدورة"],1290,V(78.08),t,size=72,col=IV,key="الدورة",keycol=GL)
def s7(x,t):
    sky(x,t,warm=0.3); t0=V(85.0); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,700,300,k,t,12)
    na=V(86.72); bl=V(88.72); qa=V(91.12); out=eio(seg(t,qa-0.3,qa))
    # activity dots vs impact arrow
    ka=eo(seg(t,na,na+0.6))*(1-eio(seg(t,bl,bl+0.6)))
    if ka>0:
        rng=np.random.default_rng(5)
        for j in range(26):
            px=rng.uniform(220,860); py=rng.uniform(520,880)+10*np.sin(t*3+j)
            circle(x,px,py,rng.uniform(12,22),(0.8,0.82,0.9,1),0.7*ka)
    kb=back(seg(t,bl,bl+0.5))
    if kb>0: popin(x,540,700,kb*(1-out),lambda:(radial(x,0,0,330,GOLD,0.45),circle(x,0,0,130,LGOLD,1),blit(x,mi(0xe8e5,140,NAVY),0,0,1,1)))
    tl(x,["المبادرة","الناجحة"],1100 if False else 1180,t0,t,size=82,col=GL,out=out,cx=540)
    if t<bl-0.05: tl(x,["ليست","الأكثر","نشاطًا…"],1300,na,t,size=68,col=IV,out=eio(seg(t,bl-0.35,bl-0.05)),cx=540)
    else: tl(x,["بل","الأوضح","أثرًا"],1300,bl,t,size=76,col=IV,key="أثرًا",keycol=GL,out=out,cx=540)
    if t>qa-0.2: bubble_q(x,t,qa,["ما","المبادرة","التي"],["ستجوّدها","بعد","التحليل؟"],V(93.28),V(94.56),"المبادرة")
DINGS=[(3.72,1047),(7.6,1568),(9.4,1760),(11.6,1568),(16.24,1175),(17.64,1319),(18.96,1397),(19.76,1568),(22.56,1568),(26.88,1047),(30.24,1319),(33.04,1568),(39.16,1976),(41.08,1568),(44.72,1175),(46.0,1319),(47.36,1397),(48.2,1568),(50.64,1568),(56.48,1319),(59.6,1175),(60.44,1397),(61.4,1568),(62.48,1760),(66.32,1568),(70.88,1760),(72.56,1397),(75.2,1976),(78.08,1568),(80.44,1175),(81.24,1319),(82.44,1397),(83.12,1568),(84.2,1760),(88.72,1976),(91.12,1760)]
