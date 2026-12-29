STEPN=["اطلب","الإعدادات","الإدخال","الحسابات","المقارنة","اللوحة"]
STEPT=[14.04,26.08,41.4,52.68,66.68,75.64]
def progress(x,t):
    a=eo(seg(t,SC[1]-0.2,SC[1]+0.4))*(1-eio(seg(t,SC[8]-0.1,SC[8]+0.4)))
    if a<=0: return
    poly(x,[(200,325),(880,325)],(1,1,1,1),0.3*a,fill=False,lw=4,close=False)
    for i,nm in enumerate(STEPN):
        cx=880-i*136; st=V(STEPT[i]); on=t>=st; k=seg(t,st,st+0.5)
        circle(x,cx,325,25 if on else 21,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,sprite(ar(i+1),24,NAVY,b'Black'),cx,322,1,a)
        if on: pop_ring(x,cx,325,38,k,a)
        blit(x,sprite(nm,19,(255,255,254),b'Bold'),cx,362,1,a*(1 if on else 0.6))
def side_cmds(x,t): progress(x,t)
TT=["اللوحة","الإعدادات","إدخال ف1","إدخال ف2","الحسابات","المقارنة","المعلمة"]
def ttabs(act): return [(n,n==act,False,1) for n in TT]
JC=[((0.78,0.94,0.81,1),(0,97,0)),((0.87,0.92,0.97,1),(31,78,120)),((1,0.95,0.8,1),(127,96,0)),((0.99,0.89,0.84,1),(198,89,17)),((1,0.78,0.81,1),(156,0,6))]
JN=["متميز","جيد","ملائم","غير ملائم","تحتاج إلى تدخل سريع"]; JT=[0.70,0.60,0.50,0.40,0]
def jidx(p):
    for i,v in enumerate(JT):
        if p>=v: return i
    return 4
def pct(p): return ar(int(round(p*100)))+"٪"
def cellfill(x,widths,ci,r,col,a):
    if a<=0: return
    a0,b0=colx(widths,ci); cy=WY+R0+(r-0.5)*RH
    x.rectangle(a0+2,cy-RH/2+2,b0-a0-4,RH-4); rgba(col,0.85*a,x); x.fill()
def cells_text(x,widths,ci,r,txt,col,size=22):
    cx,cy=cellc(widths,ci,r); blit(x,sprite(txt,size,col,b'Black'),cx,cy,1,1)
# ---------- scenes ----------
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.4,1.2))
    if k>0:
        x.save(); x.translate(540,690); x.scale(S_(k),S_(k))
        rrect(x,140,-110,200,220,18,(1,1,1,1),1); rrect(x,140,-110,200,36,18,XG,1)
        for r in range(4): rrect(x,160,-55+r*38,160,24,6,(0.85,0.88,0.92,1),1)
        circle(x,-240,0,100,(0.43,0.31,0.9,1),1); blit(x,mi(0xe65f,110,(255,255,254)),-240,0,1,1)
        kb=back(seg(t,V(2.72),V(3.3))); arr=1-eio(seg(t,V(7.0),V(7.4)))
        if arr>0:
            poly(x,[(120,0),(-120,0)],(1,1,1,1),0.6*arr,fill=False,lw=6,close=False)
            if kb>0: x.save(); x.scale(S_(kb),S_(kb)); circle(x,0,0,52,(0.88,0.2,0.25,1),arr); blit(x,mi(0xe14b,70,(255,255,254)),0,0,1,arr); x.restore()
        kf=back(seg(t,V(8.3),V(9.2)))
        if kf>0:
            q=eio(seg(t,V(8.3),V(9.5))); fx=lerp(-240,0,q); fy=lerp(0,-20,q)
            x.save(); x.translate(fx,fy); x.scale(S_(kf),S_(kf)); radial(x,0,0,200,GOLD,0.5)
            rrect(x,-90,-110,180,220,18,(1,1,1,1),1); rrect(x,-90,-110,180,40,18,XG,1)
            blit(x,sprite("fx",56,(30,110,60),b'Black',rtl=False),0,10,1,1); rrect(x,-50,60,100,36,10,XG,1); blit(x,sprite("xlsx",22,(255,255,254),b'Black',rtl=False),0,78,1,1)
            x.restore()
        kh=back(seg(t,V(11.1),V(11.7)))
        if kh>0: x.save(); x.translate(110,90); x.scale(S_(kh),S_(kh)); circle(x,0,0,46,LGOLD,1); blit(x,mi(0xe312,52,NAVY),0,0,1,1); x.restore()
        x.restore()
    o1=eio(seg(t,V(7.0),V(7.3)))
    tl(x,["فكرة","أذكى","للخصوصية"],1110,0,t,size=82,col=GL,cx=540)
    tl(x,["لا","ترسل","بيانات","طالباتك","للذكاء","الاصطناعي"],1240,V(2.72),t,size=58,col=IV,out=o1,cx=540)
    if t>V(7.0):
        tl(x,["اطلب","منه","قالب","إكسل","بالدوال"],1240,V(7.2),t,size=62,col=IV,key="بالدوال",keycol=GL,cx=540)
        tl(x,["وأنت","تعبّئ","الأرقام","على","جهازك"],1350,V(11.12),t,size=64,col=GL,cx=540)
PL=[("صمّم لي قالبًا لمتابعة نسب الإتقان،",15.2,18.56),("فيه: إعدادات، وورقتا إدخال للفصلين،",18.64,22.08),("وحسابات، ومقارنة، ولوحة مؤشرات.",22.16,25.6)]
SHEETS=[("الإعدادات",19.08,0xe8b8),("إدخال ف١ وف٢",20.52,0xe22b),("الحسابات",22.16,0xe24a),("المقارنة",23.28,0xe8d4),("لوحة المؤشرات",24.36,0xe871)]
def s1(x,t):
    colorbg(x,1,t); send=V(25.7)
    def draw(x):
        ai_frame(x)
        if t>send:
            k=eo(seg(t,send,send+0.4)); rrect(x,WX+WW-800,WY+80,770,190,22,(0.86,0.9,1,1),k)
            for i,(s,_,_) in enumerate(PL): reveal(x,s,WX+WW-60,WY+125+i*56,28,1)
            kr=back(seg(t,send+0.5,send+0.9))
            if kr>0:
                x.save(); x.translate(WX+WW/2,WY+430); x.scale(S_(kr),S_(kr)); rrect(x,-300,-70,600,140,20,(1,1,1,1),1); rrect(x,-300,-70,600,140,20,GRID,1,fill=False,lw=2)
                rrect(x,170,-45,100,90,14,XG,1); blit(x,sprite("xlsx",26,(255,255,254),b'Black',rtl=False),220,0,1,1)
                blit(x,sprite("قالب_نسب_الإتقان.xlsx",28,(14,32,80),b'Black'),-50,0,1,1); x.restore()
        box=WY+WH-330
        if t<=send:
            rrect(x,WX+30,box,WW-60,300,26,(1,1,1,1),1); rrect(x,WX+30,box,WW-60,300,26,(0.43,0.31,0.9,1),1,fill=False,lw=3)
            for i,(s,a,b) in enumerate(PL): reveal(x,s,WX+WW-70,box+60+i*66,30,cl((t-V(a))/(V(b)-V(a))))
            cy=box+262
        else:
            rrect(x,WX+30,WY+WH-90,WW-60,64,32,(1,1,1,1),1); rrect(x,WX+30,WY+WH-90,WW-60,64,32,GRID,1,fill=False,lw=2); cy=WY+WH-58
        circle(x,WX+80,cy,26,(0.43,0.31,0.9,1),1); blit(x,mi(0xe163,26,(255,255,254)),WX+80,cy,1,1)
        if t>V(25.0):
            px,py=path(t,[(V(25.0),500,box+200),(send-0.1,WX+80,box+262),(V(27),WX+80,box+262)]); cursor(x,px,py,1,clicks(t,[send-0.05]))
    screen(x,t,draw,FULL)
    tl(x,["اكتب","له:"],1290,V(14.04),t,size=74,col=IV,key="له:",keycol=GL)
    for j,(nm,w,ic) in enumerate(SHEETS):
        kk=back(seg(t,V(w),V(w)+0.35)); cx=[760,320,760,320,540][j]; cy=1390+(j//2)*72
        chip(x,cx,cy,nm,kk,bg=LGOLD,fg=NAVY,size=30,ic=ic)
def s2(x,t):
    colorbg(x,2,t)
    lad=V(30.56); tch=V(38.12)
    def draw(x):
        cls=T_CLS[:8]
        cols=[("المرحلة",[c[0] for c in cls],1,(20,20,20)),("الفصل",[c[1] for c in cls],0.8,(16,60,170)),("الطالبات",[str(c[2]) for c in cls],0.8,(0,0,255)),("",[None]*8,1.4,(0,0,0))]
        hl={2:((1,0.95,0.7,1),0.7)}
        if V(27.3)<t<V(28.1): hl[1]=((1,0.88,0.4,1),0.5)
        draw_window(x,t,"قالب_نسب_الإتقان",cols,namebox="D5",tabs=ttabs("الإعدادات"),hl_cols=hl)
        ka=back(seg(t,lad,lad+0.4))*(1-eio(seg(t,tch-0.3,tch)))
        if ka>0:
            x.save(); x.translate(WX+190,WY+430); x.scale(S_(ka),S_(ka))
            rrect(x,-170,-250,340,520,20,(1,1,1,1),1); rrect(x,-170,-250,340,520,20,GRID,1,fill=False,lw=2)
            blit(x,sprite("سلّم الحكم",28,(14,32,80),b'Black'),0,-212,1,1)
            for i,w in enumerate((31.92,33.04,33.84,34.84,36.0)):
                kk=back(seg(t,V(w),V(w)+0.3))
                if kk<=0: continue
                yy=-150+i*86; x.save(); x.translate(0,yy); x.scale(S_(kk),S_(kk))
                rrect(x,-150,-34,300,68,14,JC[i][0],1); blit(x,sprite(JN[i],24 if i<4 else 19,JC[i][1],b'Black'),25,0,1,1)
                blit(x,sprite(("≥ "+ar(int(JT[i]*100))+"٪") if i<4 else ("< ٤٠٪"),20,JC[i][1],b'Bold'),-105,0,1,1); x.restore()
            x.restore()
        kt=back(seg(t,tch,tch+0.4))
        if kt>0:
            x.save(); x.translate(WX+WW/2,WY+420); x.scale(S_(kt),S_(kt))
            rrect(x,-420,-210,840,420,20,(1,1,1,1),1); rrect(x,-420,-210,840,420,20,GRID,1,fill=False,lw=2)
            blit(x,sprite("إسناد المعلمات",28,(14,32,80),b'Black'),0,-175,1,1)
            hdrs=["المادة"]+[c[1] for c in T_CLS[:3]]
            for c,h in enumerate(hdrs): blit(x,sprite(h,22,(255,255,254),b'Black'),300-c*200,-125,1,1)
            rrect(x,-410,-148,820,46,10,(0.12,0.16,0.35,1),1)
            for c,h in enumerate(hdrs): blit(x,sprite(h,22,(255,255,254),b'Black'),300-c*200,-125,1,1)
            for r in range(5):
                yy=-75+r*54; blit(x,sprite(T_SUBJ[r],20,(30,30,60),b'Bold'),300,yy,1,1)
                for c in range(3):
                    rrect(x,200-c*200-90,yy-20,180,40,8,(1,0.95,0.7,1),1); blit(x,sprite(T_ASSIGN[r][c],20,(0,0,200),b'Bold'),200-c*200,yy,1,1)
            x.restore()
    screen(x,t,draw,FULL)
    if t<lad: tl(x,["الإعدادات:","الفصول","وعدد","الطالبات"],1300,V(26.08),t,size=66,col=IV,key="الإعدادات:",keycol=GL,out=eio(seg(t,lad-0.3,lad)))
    elif t<tch: tl(x,["وسلّم","الحكم"],1300,lad,t,size=76,col=IV,key="الحكم",keycol=GL,out=eio(seg(t,tch-0.3,tch)))
    else: tl(x,["والمعلمة","المسندة","لكل","مادة"],1300,tch,t,size=66,col=IV,key="المسندة",keycol=GL)
def s3(x,t):
    colorbg(x,3,t)
    ty0,ty1=V(43.0),V(47.6); bad=V(48.4)
    def draw(x):
        n=int(cl((t-ty0)/(ty1-ty0))*18.99) if t>ty0 else 0
        vals=[[None]*8 for _ in range(3)]
        for idx in range(min(n,18)):
            r,c=idx//3,idx%3; vals[c][r]=str(T_IN[r][c])
        if t>bad: vals[1][2]="31"
        cols=[("المادة",T_SUBJ+[None,None],1.1,(20,20,20))]+[(T_CLS[c][1],vals[c],0.75,(0,0,255)) for c in range(3)]
        widths=draw_window(x,t,"قالب_نسب_الإتقان",cols,namebox="B4",tabs=ttabs("إدخال ف1"),hl_cols={1:((1,0.95,0.7,1),0.7),2:((1,0.95,0.7,1),0.7),3:((1,0.95,0.7,1),0.7)})
        if t>bad:
            kk=eo(seg(t,bad,bad+0.3)); cellfill(x,widths,2,4,(1,0.6,0.64,1),kk*(0.75+0.25*np.sin(t*8))); cells_text(x,widths,2,4,"31",(156,0,6),24)
            a0,b0=colx(widths,2); kc=back(seg(t,V(50.4),V(50.8)))
            if kc>0:
                x.save(); x.translate(a0-120,WY+R0+4.5*RH); x.scale(S_(kc),S_(kc)); rrect(x,-200,-34,330,68,16,(0.85,0.15,0.2,1),1)
                blit(x,sprite("أكبر من عدد طالبات الفصل!",20,(255,255,254),b'Black'),-35,0,1,1); x.restore()
        if t>ty0:
            r,c=(min(n,17))//3,(min(n,17))%3; cx,cy=cellc(widths,1+c,r+2); px,py=(cx+40,cy+20) if t<ty1 else cellc(widths,2,4)
            cursor(x,px,py,1,clicks(t,[bad-0.2]))
    screen(x,t,draw,camf(t,[(V(41.4),*FULL),(V(42.6),*FULL),(V(43.4),700,700,1.2),(V(52),700,700,1.2)]))
    tl(x,["اكتب","عدد","المتقنات","فقط"],1300,V(41.4),t,size=70,col=IV,key="المتقنات",keycol=GL)
    tl(x,["لكل","مادة","في","كل","فصل"],1410,V(45.28),t,size=58,col=IV,out=eio(seg(t,V(47.6),V(47.9))))
    if t>V(47.7): tl(x,["الزيادة","تُكشف","بالأحمر"],1410,V(47.8),t,size=62,col=IV,key="بالأحمر",keycol=(255,130,130))
def s4(x,t):
    colorbg(x,4,t)
    colr=V(63.72)
    LV=[("الفصل",58.76),("الصف",59.56),("المرحلة",60.44),("المادة",61.32),("كل معلمة",62.24)]
    def draw(x):
        cols=[("المادة",T_SUBJ+[None,None],1.1,(20,20,20)),(T_CLS[0][1],[pct(p[0]) for p in T_PCT]+[None,None],0.75,(20,20,20)),(T_CLS[1][1],[pct(p[1]) for p in T_PCT]+[None,None],0.75,(20,20,20)),("المرحلة",[pct(p[2]) for p in T_PCT]+[None,None],0.85,(20,20,20))]
        widths=draw_window(x,t,"قالب_نسب_الإتقان",cols,sel=(1,1,2,2) if t<colr else None,formula="=IF(B$28=0,\"\",'إدخال_ف1'!B4/B$28)",namebox="B5",tabs=ttabs("الحسابات"))
        ka=eo(seg(t,colr,colr+0.8))
        for r in range(6):
            for c in range(3):
                p=T_PCT[r][c]; j=jidx(p); cellfill(x,widths,1+c,r+2,JC[j][0],ka*cl((t-colr-0.06*(r+c))/0.3))
                if ka>0: cells_text(x,widths,1+c,r+2,pct(p),JC[j][1])
    screen(x,t,draw,FULL)
    kf=back(seg(t,V(55.3),V(55.7)))*(1-seg(t,V(58.5),V(58.76)))
    if kf>0:
        x.save(); x.translate(540,1250); x.scale(S_(kf),S_(kf)); rrect(x,-380,-50,760,100,24,(1,1,1,1),1)
        blit(x,sprite("نسبة الإتقان = المتقنات ÷ إجمالي الطالبات",32,(14,32,80),b'Black'),0,0,1,1); x.restore()
    cur=-1
    for i,(_,w) in enumerate(LV):
        if t>=V(w)-0.1: cur=i
    if cur>=0 and t<colr-0.1:
        for i,(nm,w) in enumerate(LV):
            kk=back(seg(t,V(w)-0.1,V(w)+0.25)); cx=[880,710,540,370,200][i]
            if kk>0:
                x.save(); x.translate(cx,1250); s_=S_(kk)*(1.12 if i==cur else 1); x.scale(s_,s_)
                rrect(x,-78,-34,156,68,34,LGOLD if i==cur else (1,1,1,1),1); blit(x,sprite(nm,24,NAVY,b'Black'),0,0,1,1); x.restore()
    tl(x,["الدوال","تحسب","نسبة","الإتقان"],1360 if t<colr else 1300,V(52.68),t,size=66,col=IV,key="نسبة",keycol=GL,out=eio(seg(t,colr-0.3,colr)) if t<colr else 0)
    if t>colr-0.05:
        tl(x,["والحكم","يظهر","بلونه"],1300,colr,t,size=70,col=IV,key="بلونه",keycol=GL)
        for i in range(5):
            kk=back(seg(t,colr+0.3+0.1*i,colr+0.6+0.1*i)); cx=[880,710,540,370,200][i]
            if kk>0:
                x.save(); x.translate(cx,1420); x.scale(S_(kk),S_(kk)); rrect(x,-80,-28,160,56,14,JC[i][0],1)
                blit(x,sprite(JN[i] if i<4 else "تدخل سريع",20,JC[i][1],b'Black'),0,0,1,1); x.restore()
def s5(x,t):
    colorbg(x,5,t)
    def draw(x):
        cols=[("المادة",[c[0] for c in T_CMP[:6]]+[None,None],1.0,(20,20,20)),("ف١",[pct(c[1]) for c in T_CMP[:6]]+[None,None],0.6,(20,20,20)),("ف٢",[pct(c[2]) for c in T_CMP[:6]]+[None,None],0.6,(20,20,20)),
              ("الفرق",[None]*8,0.65,(0,0,0)),("الاتجاه",[None]*8,0.85,(0,0,0))]
        hl={}
        if V(70.9)<t<V(71.9): hl[3]=((1,0.88,0.4,1),0.45)
        if V(71.9)<t<V(73.4): hl[4]=((1,0.88,0.4,1),0.45)
        widths=draw_window(x,t,"قالب_نسب_الإتقان",cols,namebox="G4",tabs=ttabs("المقارنة"),hl_cols=hl)
        for r,(nm,a,b,d) in enumerate(T_CMP[:6]):
            k=cl((t-V(71.0)-0.1*r)/0.3)
            if k<=0: continue
            up=d>0; g=(0,128,0) if up else ((192,0,0) if d<0 else (90,90,90))
            cx,cy=cellc(widths,3,r+2); blit(x,sprite(("+" if up else ("−" if d<0 else ""))+ar(abs(int(round(d*100))))+"٪",22,g,b'Black'),cx,cy,1,k)
            if t>V(71.96)+0.1*r:
                cx,cy=cellc(widths,4,r+2)
                pulse=1+0.15*np.sin(t*7) if ((up and t>V(73.56)) or ((not up) and t>V(74.56))) else 1
                blit(x,sprite("تحسّن" if up else "تراجع",22,g,b'Black'),cx+18,cy,1,1)
                blit(x,mi(0xe5d8 if up else 0xe5db,int(28*pulse),g),cx-50,cy,1,1)
    screen(x,t,draw,FULL)
    tl(x,["المقارنة:","ف١","أمام","ف٢"],1300,V(66.68),t,size=72,col=IV,key="المقارنة:",keycol=GL)
    tl(x,["الفرق","•","اتجاه","التغير"],1410,V(71.0),t,size=60,col=IV)
def s6(x,t):
    colorbg(x,6,t); f0=V(76.0)
    def draw(x):
        dash(x,t,cl((t-f0)/2.4),ttabs("اللوحة"))
        kr=t>V(78.64)
        if kr:
            vals=LVL["الصف"][1]; order=sorted(range(4),key=lambda i:-vals[i])
            px0=WX+WW/2+20
            for rank,i in enumerate(order):
                kk=back(seg(t,V(78.64)+0.15*rank,V(78.64)+0.15*rank+0.35))
                bx=px0+(WW/2-40)-60-i*100; h=170*vals[i]/100
                if kk>0: x.save(); x.translate(bx,WY+245+235-h-55); x.scale(S_(kk),S_(kk)); circle(x,0,0,20,LGOLD if rank==0 else (0.12,0.16,0.35,1),1); blit(x,sprite(ar(rank+1),22,NAVY if rank==0 else (255,255,254),b'Black'),0,-2,1,1); x.restore()
    screen(x,t,draw,FULL)
    tl(x,["لوحة","المؤشرات"],1290,V(75.64),t,size=74,col=IV,key="المؤشرات",keycol=GL)
    tl(x,["بطاقات","•","ترتيب","•","رسوم"],1400,V(77.52),t,size=58,col=IV,out=eio(seg(t,V(81.3),V(81.5))))
    if t>V(81.4): tl(x,["تتحدّث","وحدها"],1400,V(81.52),t,size=70,col=GL)
def s7(x,t):
    colorbg(x,7,t)
    de=V(86.32); ps=V(88.0)
    def draw(x):
        if t<de: vals=[[str(T_IN[r][c]) for r in range(6)]+[None,None] for c in range(3)]
        elif t<ps: vals=[[None]*8 for c in range(3)]
        else:
            n=int(cl((t-ps)/0.7)*6); vals=[[str(max(5,T_IN[r][c]-3+((r*7+c*3)%6))) if r<n else None for r in range(6)]+[None,None] for c in range(3)]
        cols=[("المادة",T_SUBJ+[None,None],1.1,(20,20,20))]+[(T_CLS[c][1],vals[c],0.75,(0,0,255)) for c in range(3)]
        draw_window(x,t,"قالب_نسب_الإتقان",cols,sel=(1,3,2,7) if t>V(85.9) else None,namebox="B4",tabs=ttabs("إدخال ف1"),hl_cols={1:((1,0.95,0.7,1),0.7),2:((1,0.95,0.7,1),0.7),3:((1,0.95,0.7,1),0.7)})
        px,py=path(t,[(V(83.3),700,900),(V(85.5),WX+WW-300,WY+R0+RH*1.5),(V(86.0),WX+200,WY+R0+RH*6.5),(V(89.3),WX+300,WY+R0+RH*7)])
        cursor(x,px,py,1,clicks(t,[V(85.55)]))
    screen(x,t,draw,FULL)
    keycaps(x,540,1240,["Ctrl","S"],back(seg(t,V(85.0),V(85.3)))*(1-seg(t,V(85.9),V(86.1))))
    keycaps(x,540,1240,["Delete"],back(seg(t,de-0.2,de+0.1))*(1-seg(t,de+0.6,de+0.9)))
    keycaps(x,540,1240,["Ctrl","V"],back(seg(t,ps-0.2,ps+0.1))*(1-seg(t,ps+0.6,ps+0.9)))
    kr=back(seg(t,V(83.6),V(84.0)))
    if kr>0: x.save(); x.translate(900,1140); x.rotate(t*2); x.scale(S_(kr),S_(kr)); circle(x,0,0,52,LGOLD,1); blit(x,mi(0xe863,64,NAVY),0,0,1,1); x.restore()
    tl(x,["لكل","اختبار","جديد"],1330,V(83.24),t,size=70,col=IV,key="جديد",keycol=GL)
    tl(x,["احفظ","نسخة","•","امسح","الأصفر","•","أدخل"],1440,V(85.12),t,size=54,col=IV,key="الأصفر",keycol=GL)
def s8(x,t):
    sky(x,t,warm=0.3); t0=V(89.52); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,720,300,k,t,12)
    kb=back(seg(t,t0-0.2,t0+0.5))
    if kb>0:
        x.save(); x.translate(540,720); x.scale(S_(kb),S_(kb)); radial(x,0,0,380,GOLD,0.4)
        rrect(x,-200,-130,400,250,20,(0.15,0.18,0.3,1),1); rrect(x,-180,-110,360,210,10,(1,1,1,1),1); rrect(x,-240,120,480,24,10,(0.3,0.33,0.45,1),1)
        circle(x,0,-5,70,LGOLD,1); blit(x,mi(0xe897,80,NAVY),0,-5,1,1); x.restore()
        kc=back(seg(t,V(92.04)-0.1,V(92.04)+0.4))
        if kc>0: x.save(); x.translate(720,580); x.scale(S_(kc),S_(kc)); circle(x,0,0,60,(0.15,0.68,0.45,1),1); blit(x,mi(0xe5ca,72,(255,255,254)),0,0,1,1); x.restore()
    qa=V(94.96); out=eio(seg(t,qa-0.3,qa))
    tl(x,["البيانات","لم","تغادر","جهازك…"],1180,t0,t,size=78,col=GL,out=out,cx=540)
    tl(x,["والتحليل","جاهز","في","كل","مرة"],1300,V(92.04),t,size=70,col=IV,out=out,cx=540)
    if t>qa-0.2: bubble_q(x,t,qa,["على","أي","مستوى"],["تحتاج","التحليل؟"],V(97.4),V(98.5),"مستوى")
DINGS=[(2.72,1047),(9.28,1568),(11.12,1760),(14.04,1568),(19.08,1175),(20.52,1319),(22.16,1397),(23.28,1568),(24.36,1760),(25.7,1976),(26.08,1568),(31.92,1175),(33.04,1319),(33.84,1397),(34.84,1568),(36.0,1760),(38.12,1568),(41.4,1568),(48.4,1047),(52.68,1568),(58.76,1175),(59.56,1319),(60.44,1397),(61.32,1568),(62.24,1760),(63.72,1976),(66.68,1568),(73.56,1760),(74.56,1047),(75.64,1568),(78.64,1760),(81.52,1976),(83.24,1568),(86.32,1047),(88.0,1319),(89.52,1760),(92.04,1976),(97.4,1976)]
