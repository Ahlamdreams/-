STEPN=["اطلب","الإدخال","التحليل","اللوحة","عبّئ"]
STEPT=[14.64,28.6,37.36,47.44,53.96]
def progress(x,t):
    a=eo(seg(t,SC[1]-0.2,SC[1]+0.4))*(1-eio(seg(t,SC[7]-0.1,SC[7]+0.4)))
    if a<=0: return
    poly(x,[(200,325),(880,325)],(1,1,1,1),0.3*a,fill=False,lw=4,close=False)
    for i,nm in enumerate(STEPN):
        cx=880-i*170; st=V(STEPT[i]); on=t>=st; k=seg(t,st,st+0.5)
        circle(x,cx,325,26 if on else 22,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,sprite(ar(i+1),26,NAVY,b'Black'),cx,322,1,a)
        if on: pop_ring(x,cx,325,40,k,a)
        blit(x,sprite(nm,20,(255,255,254),b'Bold'),cx,362,1,a*(1 if on else 0.6))
def side_cmds(x,t): progress(x,t)
def ai_frame(x):
    rrect(x,WX,WY,WW,WH,14,(0.98,0.98,1,1),1)
    rrect(x,WX,WY,WW,56,14,(0.93,0.93,0.98,1),1); x.rectangle(WX,WY+30,WW,26); rgba((0.93,0.93,0.98,1),1,x); x.fill()
    blit(x,mi(0xe65f,30,(110,80,230)),WX+WW-36,WY+28,1,1); sp=sprite("مساعد الذكاء الاصطناعي",24,(40,40,60),b'Bold'); blit(x,sp,WX+WW-64-sp['adv']/2,WY+28,1,1)
def reveal(x,txt,right,y,size,q,col=(30,30,60),wt=b'Bold'):
    if q<=0: return
    sp=sprite(txt,size,col,wt); w=sp['adv']
    x.save(); x.rectangle(right-w*q-2,y-size,w*q+4,size*2); x.clip(); blit(x,sp,right-w/2,y,1,1); x.restore()
TABS=["لوحة المؤشرات","الإدخال","الصف","المرحلة","المعلمة","المادة"]
def tabs_for(active,gold=None): return [(n,n==active,False,1) for n in TABS]
CLS=["خامس أ","خامس ب","سادس أ","سادس ب"]; TCH=["معلمة أ","معلمة ب","معلمة ج"]; SUBJ=["الرياضيات","العلوم","العربية","الإنجليزية"]
def mkdata(seed):
    rg=np.random.default_rng(seed); rows=[]
    for i in range(8): rows.append((CLS[i%4],TCH[i%3],SUBJ[(i*3)%4],"طالبة %d"%(i+1),str(int(rg.integers(42,99)))))
    return rows
D1=mkdata(5); D2=mkdata(23)
def input_cols(data,n,al=1):
    cols=[]
    for c,h in enumerate(["الصف","المعلمة","المادة","الرمز","الدرجة"]):
        vals=[(data[r][c],al) if r<n else None for r in range(8)]
        cols.append((h,vals,0.94,(16,60,170) if c==3 else ((20,20,20) if c<3 else (140,60,10))))
    return cols
LVL={"الصف":(CLS,[78,64,85,71],"A"),"المرحلة":(["الصف الخامس","الصف السادس"],[71,78],"A"),"المعلمة":(TCH,[76,68,80],"B"),"المادة":(SUBJ,[62,74,81,69],"C")}
def level_cols(k,fill):
    labs,vals,_=LVL[k]
    n=[str(int(30*fill)) if fill>0 else "—" for _ in labs]
    p=[(ar(int(v*fill))+"٪") if fill>0 else "—" for v in vals]
    pad=lambda L:list(L)+[None]*(8-len(L))
    return [(k,pad(labs),1,(20,20,20)),("عدد الطالبات",pad(n),1,(80,80,80)),("المتقنات",pad(["—"]*len(labs)),1,(80,80,80)),("نسبة الإتقان",pad(p),1,(30,110,60))]
def lvl_formula(k):
    col=LVL[k][2]
    return "=COUNTIFS(الإدخال!%s:%s,A2,الإدخال!E:E,\">=70\")/COUNTIF(الإدخال!%s:%s,A2)"%(col,col,col,col)
def dash(x,t,fill,tabs):
    rrect(x,WX,WY,WW,WH,14,(0.96,0.97,0.98,1),1)
    rrect(x,WX,WY,WW,44,14,XG,1); x.rectangle(WX,WY+24,WW,20); rgba(XG,1,x); x.fill()
    blit(x,sprite("تحليل النتائج",24,(255,255,254),b'Bold'),WX+WW/2,WY+21,1,1)
    for j,c in enumerate(((1,0.37,0.34),(1,0.75,0.2),(0.3,0.8,0.35))): circle(x,WX+26+j*24,WY+22,7,c+(1,),1)
    blit(x,sprite("لوحة مؤشرات نتائج الاختبار",28,(14,32,80),b'Black'),WX+WW/2,WY+76,1,1)
    G=(0.82,0.84,0.88,1); f=eo(fill)
    KP=[("عدد الطالبات",120,""),("المتوسط",73,""),("نسبة الإتقان",74,"٪"),("تحتاج دعمًا",18,"")]
    for j,(lab,v,suf) in enumerate(KP):
        bx=WX+WW-130-j*230; rrect(x,bx-105,WY+105,210,120,16,(1,1,1,1),1)
        c=[(16,60,170),(30,110,60),(110,80,230),(200,90,20)][j]
        blit(x,sprite(ar(int(v*f))+suf if fill>0 else "—",46,c if fill>0 else (170,170,180),b'Black'),bx,WY+150,1,1)
        blit(x,sprite(lab,20,(80,80,100),b'Bold'),bx,WY+200,1,1)
    # class bars (right)
    px0,py0=WX+WW/2+20,WY+245; rrect(x,px0,py0,WW/2-40,270,16,(1,1,1,1),1)
    blit(x,sprite("الإتقان حسب الصف",22,(14,32,80),b'Black'),px0+(WW/2-40)/2,py0+26,1,1)
    for j,(lab,v) in enumerate(zip(CLS,LVL["الصف"][1])):
        bx=px0+(WW/2-40)-60-j*100; h=170*(v/100)*(f if fill>0 else 0.35)
        rrect(x,bx-28,py0+235-h,56,h,8,(0.13,0.4,0.8,1) if fill>0 else G,1)
        if fill>0: blit(x,sprite(ar(int(v*f))+"٪",18,(30,30,30),b'Bold'),bx,py0+222-h,1,1)
        blit(x,sprite(lab,17,(60,60,80),b'Bold'),bx,py0+252,1,1)
    # stage donuts (left)
    px1=WX+20; rrect(x,px1,py0,WW/2-40,270,16,(1,1,1,1),1)
    blit(x,sprite("حسب المرحلة",22,(14,32,80),b'Black'),px1+(WW/2-40)/2,py0+26,1,1)
    for j,(lab,v) in enumerate(zip(["الخامس","السادس"],LVL["المرحلة"][1])):
        bx=px1+(WW/2-40)-115-j*200; by=py0+140
        x.new_path(); x.arc(bx,by,62,0,6.2832); x.set_line_width(20); rgba(G,1,x); x.stroke()
        if fill>0: x.new_path(); x.arc(bx,by,62,-1.5708,-1.5708+6.2832*v/100*f); rgba((0.15,0.62,0.42,1),1,x); x.stroke()
        blit(x,sprite(ar(int(v*f))+"٪" if fill>0 else "—",28,(30,30,30),b'Black'),bx,by,1,1)
        blit(x,sprite(lab,18,(60,60,80),b'Bold'),bx,by+95,1,1)
    # subjects hbars (right bottom), teachers (left bottom)
    for side,(title,labs,vals,col) in enumerate((("حسب المادة",SUBJ,LVL["المادة"][1],(0.43,0.31,0.9,1)),("حسب المعلمة",TCH,LVL["المعلمة"][1],(0.92,0.5,0.15,1)))):
        bx0=px0 if side==0 else px1; by0=WY+530; w=WW/2-40
        rrect(x,bx0,by0,w,190,16,(1,1,1,1),1); blit(x,sprite(title,22,(14,32,80),b'Black'),bx0+w/2,by0+24,1,1)
        for j,(lab,v) in enumerate(zip(labs,vals)):
            yy=by0+60+j*34; blit(x,sprite(lab,17,(60,60,80),b'Bold'),bx0+w-60,yy,1,1)
            L=(w-170)*(v/100)*(f if fill>0 else 0.5); rrect(x,bx0+w-115-L,yy-11,L,22,6,col if fill>0 else G,1)
            if fill>0: blit(x,sprite(ar(int(v*f))+"٪",16,(30,30,30),b'Bold'),bx0+w-140-L,yy,1,1)
    # tabs
    x.rectangle(WX,WY+WH-50,WW,50); rgba((0.95,0.95,0.95,1),1,x); x.fill()
    px=WX+WW-30
    for nm,act,gold,al in tabs:
        sp=sprite(nm,20,(20,20,20) if act else (90,90,90),b'Bold' if act else b'Regular'); w=sp['adv']+40
        if act: rrect(x,px-w,WY+WH-50,w,40,6,(1,1,1,1),1); x.rectangle(px-w,WY+WH-14,w,4); rgba(XG,1,x); x.fill()
        blit(x,sp,px-w/2,WY+WH-30,1,1); px-=w+6
    rrect(x,WX,WY,WW,WH,14,(0.75,0.77,0.8,1),1,fill=False,lw=2)
# ---------- scenes ----------
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.4,1.2))
    if k>0:
        x.save(); x.translate(540,690); x.scale(S_(k),S_(k))
        # data sheet (right) -> AI (left) blocked
        rrect(x,140,-110,200,220,18,(1,1,1,1),1); rrect(x,140,-110,200,36,18,XG,1)
        for r in range(4): rrect(x,160,-55+r*38,160,24,6,(0.85,0.88,0.92,1),1)
        blit(x,mi(0xe7ef,50,NAVY),240,145,1,1)
        circle(x,-240,0,100,(0.43,0.31,0.9,1),1); blit(x,mi(0xe65f,110,(255,255,254)),-240,0,1,1)
        kb=back(seg(t,V(2.72),V(3.3)))
        arr=1-eio(seg(t,V(7.0),V(7.4)))
        if arr>0:
            poly(x,[(120,0),(-120,0)],(1,1,1,1),0.6*arr,fill=False,lw=6,close=False)
            if kb>0: x.save(); x.scale(S_(kb),S_(kb)); circle(x,0,0,52,(0.88,0.2,0.25,1),arr); blit(x,mi(0xe14b,70,(255,255,254)),0,0,1,arr); x.restore()
        kf=back(seg(t,V(8.4),V(9.3)))
        if kf>0:
            q=eio(seg(t,V(8.4),V(9.6))); fx=lerp(-240,0,q); fy=lerp(0,-20,q)
            x.save(); x.translate(fx,fy); x.scale(S_(kf),S_(kf)); radial(x,0,0,200,GOLD,0.5)
            rrect(x,-90,-110,180,220,18,(1,1,1,1),1); rrect(x,-90,-110,180,40,18,XG,1)
            blit(x,sprite("fx",56,(30,110,60),b'Black',rtl=False),0,10,1,1); rrect(x,-50,60,100,36,10,XG,1); blit(x,sprite("xlsx",22,(255,255,254),b'Black',rtl=False),0,78,1,1)
            x.restore()
        kh=back(seg(t,V(12.1),V(12.7)))
        if kh>0: x.save(); x.translate(110,90); x.scale(S_(kh),S_(kh)); circle(x,0,0,46,LGOLD,1); blit(x,mi(0xe312,52,NAVY),0,0,1,1); x.restore()
        x.restore()
    o1=eio(seg(t,V(7.0),V(7.3)))
    tl(x,["فكرة","أذكى","للخصوصية"],1110,0,t,size=82,col=GL,cx=540)
    tl(x,["لا","ترسل","بيانات","طلابك","للذكاء","الاصطناعي"],1240,V(2.72),t,size=58,col=IV,key="لا",keycol=(255,120,120),out=o1,cx=540)
    if t>V(7.0):
        tl(x,["اطلب","منه","ملف","إكسل","جاهزًا","بالدوال"],1240,V(7.2),t,size=60,col=IV,key="بالدوال",keycol=GL,cx=540)
        tl(x,["وأنت","تعبّئ","البيانات","فقط"],1350,V(12.08),t,size=66,col=GL,cx=540)
PL=[("صمّم لي ملف إكسل لتحليل نتائج الاختبار،",15.84,19.84),("فيه ورقة لإدخال الدرجات،",19.92,22.4),("وأوراق تحسب نسب الإتقان تلقائيًا بالدوال،",22.48,26.56),("ولوحة مؤشرات.",26.68,28.0)]
def s1(x,t):
    colorbg(x,1,t)
    send=V(28.2)
    def draw(x):
        ai_frame(x)
        if t>send:
            k=eo(seg(t,send,send+0.4)); rrect(x,WX+WW-760,WY+80,730,220,22,(0.86,0.9,1,1),k)
            for i,(s,_,_) in enumerate(PL): reveal(x,s,WX+WW-60,WY+120+i*50,24,1)
        box=WY+WH-310
        if t<=send:
            rrect(x,WX+30,box,WW-60,280,26,(1,1,1,1),1); rrect(x,WX+30,box,WW-60,280,26,(0.43,0.31,0.9,1),1,fill=False,lw=3)
            for i,(s,a,b) in enumerate(PL): reveal(x,s,WX+WW-70,box+50+i*56,26,cl((t-V(a))/(V(b)-V(a))))
            for kw,w,col in (("ورقة لإدخال الدرجات",20.36,(1,0.88,0.5,1)),):
                pass
        else:
            rrect(x,WX+30,WY+WH-90,WW-60,64,32,(1,1,1,1),1); rrect(x,WX+30,WY+WH-90,WW-60,64,32,GRID,1,fill=False,lw=2)
        cy=box+250 if t<=send else WY+WH-58
        circle(x,WX+80,cy,26,(0.43,0.31,0.9,1),1); blit(x,mi(0xe163,26,(255,255,254)),WX+80,cy,1,1)
        if t>V(27.4):
            px,py=path(t,[(V(27.4),500,box+200),(send-0.1,WX+80,box+250),(V(30),WX+80,box+250)])
            cursor(x,px,py,1,clicks(t,[send-0.05]))
    screen(x,t,draw,camf(t,[(V(14.6),*FULL),(V(15.5),540,1000,1.15),(V(27.6),540,1000,1.15),(V(28.3),*FULL)]))
    tl(x,["اكتب","له:"],1300,V(14.64),t,size=76,col=IV,key="له:",keycol=GL)
    for j,(kw,w,ic) in enumerate((("ورقة إدخال",20.36,0xe22b),("نسب الإتقان بالدوال",23.84,0xe24a),("لوحة مؤشرات",26.68,0xe871))):
        kk=back(seg(t,V(w),V(w)+0.35)); chip(x,540,1410+j*72,kw,kk,bg=LGOLD,fg=NAVY,size=32,ic=ic)
def s2(x,t):
    colorbg(x,2,t)
    sw=V(30.7)
    def draw(x):
        if t<sw:
            ai_frame(x); k=back(seg(t,V(28.6),V(29.1)))
            x.save(); x.translate(WX+WW/2,WY+400); x.scale(S_(k),S_(k))
            rrect(x,-360,-200,720,400,24,(1,1,1,1),1); rrect(x,-360,-200,720,400,24,GRID,1,fill=False,lw=2)
            rrect(x,180,-170,150,150,20,XG,1); blit(x,sprite("xlsx",34,(255,255,254),b'Black',rtl=False),255,-95,1,1)
            blit(x,sprite("تحليل_النتائج.xlsx",30,(14,32,80),b'Black'),-30,-120,1,1)
            for i,n in enumerate(TABS): blit(x,sprite("• ورقة: "+n,22,(60,60,90),b'Bold'),0+(i%2)*-300+150-0,10+(i//2)*50,1,cl((t-V(29.2)-0.12*i)/0.3))
            x.restore()
        else:
            hl={}
            for c,w in enumerate((32.64,33.4,34.44,35.48)):
                if V(w)-0.1<t: hl[c if c<3 else 4]=((1,0.88,0.4,1),0.4*eo(seg(t,V(w)-0.1,V(w)+0.2))*(1-seg(t,V(w)+1.0,V(w)+1.3)))
            draw_window(x,t,"تحليل النتائج",input_cols(D1,0),namebox="A2",tabs=tabs_for("الإدخال"),hl_cols=hl)
    screen(x,t,draw,camf(t,[(V(28.6),*FULL),(V(36.5),*FULL)]))
    tl(x,["ملف","منظّم","جاهز"],1300,V(28.6),t,size=72,col=IV,key="منظّم",keycol=GL,out=eio(seg(t,sw-0.3,sw)))
    if t>sw-0.1:
        tl(x,["ورقة","الإدخال:"],1290,V(30.88),t,size=70,col=IV,key="الإدخال:",keycol=GL)
        tl(x,["الصف","•","المعلمة","•","المادة","•","الدرجات"],1400,V(32.64),t,size=54,col=IV)
def s3(x,t):
    colorbg(x,3,t)
    seq=[("الصف",39.36),("المرحلة",41.72),("المعلمة",43.4),("المادة",45.64)]
    cur=0
    for i,(_,w) in enumerate(seq):
        if t>=V(w)-0.2: cur=i
    k=seq[cur][0]
    def draw(x):
        widths=draw_window(x,t,"تحليل النتائج",level_cols(k,0),sel=(3,3,2,2),formula=lvl_formula(k),namebox="D2",tabs=tabs_for(k))
        tp=tab_pos(tabs_for(k),TABS.index(k))
        px,py=path(t,[(V(37.4),700,900)]+[(V(w)-0.25,*tab_pos(tabs_for(n),TABS.index(n))) for n,w in seq]+[(V(47.3),tp[0]+40,tp[1]-60)])
        cursor(x,px,py,1,clicks(t,[V(w)-0.2 for _,w in seq]))
    screen(x,t,draw,camf(t,[(V(37.36),*FULL),(V(47.4),*FULL)]))
    tl(x,["أوراق","التحليل:","نسب","الإتقان"],1290,V(37.36),t,size=66,col=IV,key="التحليل:",keycol=GL)
    kk=back(seg(t,V(seq[cur][1])-0.2,V(seq[cur][1])+0.2))
    chip(x,540,1410,"على مستوى "+("كل معلمة" if k=="المعلمة" else k),kk,bg=LGOLD,fg=NAVY,size=44,ic=[0xe7ef,0xe80c,0xe7fd,0xe865][cur])
    kf=back(seg(t,V(38.2),V(38.6)))
    chip(x,540,1515,"الدالة جاهزة… تنتظر البيانات",kf,bg=(1,1,1,1),fg=(30,110,60),size=28,ic=0xe24a)
def s4(x,t):
    colorbg(x,4,t)
    def draw(x): dash(x,t,0,tabs_for("لوحة المؤشرات"))
    screen(x,t,draw,camf(t,[(V(47.44),*FULL),(V(53.9),*FULL)]))
    tl(x,["الصفحة","الأولى:","لوحة","مؤشرات"],1290,V(47.44),t,size=66,col=IV,key="لوحة",keycol=GL)
    tl(x,["تتحدّث","وحدها"],1400,V(51.92),t,size=70,col=GL)
def s5(x,t):
    colorbg(x,5,t)
    ps=V(56.8); sw=V(59.1); f0=V(61.28)
    def draw(x):
        if t<sw:
            n=int(cl((t-ps)/0.8)*8) if t>ps else 0
            draw_window(x,t,"تحليل النتائج",input_cols(D1,n),sel=(0,4,2,1+max(n,1)) if t>ps else (0,0,2,2),namebox="A2",tabs=tabs_for("الإدخال"))
            tp=tab_pos(tabs_for("الإدخال"),0)
            px,py=path(t,[(V(54),700,900),(ps-0.6,WX+WW-140,WY+R0+RH*1.5),(ps+0.6,WX+WW-140,WY+R0+RH*1.5),(sw-0.2,*tp)])
            cursor(x,px,py,1,clicks(t,[ps-0.5,sw-0.15]))
        else:
            fill=cl((t-f0)/2.6)
            dash(x,t,fill,tabs_for("لوحة المؤشرات"))
    screen(x,t,draw,camf(t,[(V(54),*FULL),(V(65.5),*FULL)]))
    kl=back(seg(t,V(54.64),V(55.1)))*(1-seg(t,V(56.5),V(56.8)))
    chip(x,540,1240,"على جهازك فقط",kl,bg=(1,1,1,1),fg=(30,110,60),size=36,ic=0xe31e)
    keycaps(x,540,1240,["Ctrl","V"],back(seg(t,ps-0.2,ps+0.1))*(1-seg(t,ps+0.6,ps+0.9)))
    if t<V(59.0):
        tl(x,["افتح","الملف","والصق","الدرجات"],1330,V(54.64),t,size=70,col=IV,key="والصق",keycol=GL,out=eio(seg(t,V(58.8),V(59.1))))
    else:
        tl(x,["الدوال","تعمل…"],1300,V(59.12),t,size=78,col=GL)
        tl(x,["النسب","تُحسب","•","الرسوم","تتحرك"],1410,V(61.28),t,size=58,col=IV)
def s6(x,t):
    colorbg(x,6,t)
    de=V(70.56); ps=V(71.92)
    def draw(x):
        if t<de: data,n=D1,8
        elif t<ps: data,n=D1,0
        else: data,n=D2,int(cl((t-ps)/0.7)*8)
        draw_window(x,t,"تحليل النتائج",input_cols(data,n),sel=(0,4,2,9) if t>V(69.6) else None,namebox="A2",tabs=tabs_for("الإدخال"))
        px,py=path(t,[(V(65.6),700,900),(V(69.3),WX+WW-100,WY+R0+RH*1.5),(V(70.2),WX+200,WY+R0+RH*8.5),(V(73.4),WX+300,WY+R0+RH*9)])
        cursor(x,px,py,1,clicks(t,[V(69.35)]))
    screen(x,t,draw,camf(t,[(V(65.56),*FULL),(V(73.4),*FULL)]))
    keycaps(x,540,1240,["Delete"],back(seg(t,de-0.2,de+0.1))*(1-seg(t,de+0.6,de+0.9)))
    keycaps(x,540,1240,["Ctrl","V"],back(seg(t,ps-0.2,ps+0.1))*(1-seg(t,ps+0.6,ps+0.9)))
    kr=back(seg(t,V(67.84),V(68.3)))
    if kr>0:
        x.save(); x.translate(900,1140); x.rotate(t*2); x.scale(S_(kr),S_(kr)); circle(x,0,0,52,LGOLD,1); blit(x,mi(0xe863,64,NAVY),0,0,1,1); x.restore()
    tl(x,["الأجمل:","ملف","واحد","لكل","اختبار"],1330,V(65.56),t,size=66,col=IV,key="الأجمل:",keycol=GL)
    tl(x,["امسح","الدرجات","•","أدخل","الجديدة"],1440,V(70.56),t,size=56,col=IV,key="امسح",keycol=GL)
def s7(x,t):
    sky(x,t,warm=0.3); t0=V(73.44); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,720,300,k,t,12)
    kb=back(seg(t,t0-0.2,t0+0.5))
    if kb>0:
        x.save(); x.translate(540,720); x.scale(S_(kb),S_(kb)); radial(x,0,0,380,GOLD,0.4)
        rrect(x,-200,-130,400,250,20,(0.15,0.18,0.3,1),1); rrect(x,-180,-110,360,210,10,(1,1,1,1),1); rrect(x,-240,120,480,24,10,(0.3,0.33,0.45,1),1)
        circle(x,0,-5,70,LGOLD,1); blit(x,mi(0xe897,80,NAVY),0,-5,1,1); x.restore()
        kc=back(seg(t,V(76.04)-0.1,V(76.04)+0.4))
        if kc>0: x.save(); x.translate(720,580); x.scale(S_(kc),S_(kc)); circle(x,0,0,60,(0.15,0.68,0.45,1),1); blit(x,mi(0xe5ca,72,(255,255,254)),0,0,1,1); x.restore()
    qa=V(79.2); out=eio(seg(t,qa-0.3,qa))
    tl(x,["البيانات","لم","تغادر","جهازك…"],1180,t0,t,size=78,col=GL,out=out,cx=540)
    tl(x,["والتحليل","جاهز","في","كل","مرة"],1300,V(76.04),t,size=70,col=IV,out=out,cx=540)
    if t>qa-0.2: bubble_q(x,t,qa,["على","أي","مستوى"],["تحتاج","التحليل؟"],V(81.72),V(83.0),"مستوى")
DINGS=[(2.72,1047),(9.28,1568),(12.08,1760),(14.64,1568),(20.36,1175),(23.84,1319),(26.68,1397),(28.2,1760),(28.6,1568),(30.88,1319),(37.36,1568),(39.36,1175),(41.72,1319),(43.4,1397),(45.64,1568),(47.44,1568),(51.92,1760),(56.8,1319),(59.12,1568),(61.28,1760),(62.64,1976),(65.56,1568),(70.56,1047),(71.92,1319),(73.44,1760),(76.04,1976),(81.72,1976)]
