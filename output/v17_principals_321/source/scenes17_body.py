def mi(code,size,col=(255,255,255)): return sprite(chr(code),size,col,kind='mi',rtl=False)
def chip(x,txt,cx,cy,k,a,gold=False,icon=None,fs=40):
    if k<=0: return
    sp=sprite(txt,fs,(14,32,80) if gold else (255,255,255),b'Bold'); w=sp['adv']+60+(56 if icon else 0); h=fs+34
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k))
    rrect(x,-w/2,-h/2+6,w,h,h/2,(0,0,0),0.25*a); rrect(x,-w/2,-h/2,w,h,h/2,GOLD if gold else CARD,a)
    if not gold: rrect(x,-w/2,-h/2,w,h,h/2,GOLD,a,fill=False,lw=3)
    if icon: ic=mi(icon,fs+4,(14,32,80) if gold else (246,196,72)); blit(x,ic,w/2-38,0,1,a); blit(x,sp,-28,-3,1,a)
    else: blit(x,sp,0,-3,1,a)
    x.restore()
def icon_disc(x,code,cx,cy,r,k,a,gold=False,glow=0):
    if k<=0: return
    if glow>0: radial(x,cx,cy,r*2.6*k,GOLD,0.4*glow*a)
    circle(x,cx,cy,r*k,GOLD if gold else CARD,a); circle(x,cx,cy,r*k,WHITE if not gold else GOLD2,a*0.8,fill=False,lw=4)
    blit(x,mi(code,int(r*1.15),(14,32,80) if gold else (255,255,255)),cx,cy,k,a)
def monitor(x,cx,cy,s,a,glow=0,t=0):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    if glow>0: radial(x,0,-20,260,(0.4,0.6,1.0),0.35*glow*a)
    rrect(x,-160,-120,320,210,18,WHITE,a); rrect(x,-146,-106,292,182,10,(0.12,0.3,0.62),a)
    for i in range(3): rrect(x,-120,-80+i*44,lerp(80,220,(math.sin(t*2+i)+1)/2),22,8,mix((0.3,0.5,0.9),GOLD,i==1),a*0.9)
    rrect(x,-20,90,40,40,4,WHITE,a); rrect(x,-80,126,160,16,8,WHITE,a); x.restore()
def board(x,cx,cy,s,a):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    rrect(x,-170,-120,340,220,12,(0.55,0.4,0.25),a); rrect(x,-156,-106,312,192,6,(0.12,0.3,0.22),a)
    for i in range(3): poly(x,[(-120,-60+i*45),(lerp(0,110,i/2),-60+i*45)],WHITE,a*0.7,fill=False,lw=5,close=False)
    x.restore()
def book(x,cx,cy,s,a):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    poly(x,[(0,-90),(-170,-110),(-170,100),(0,120)],WHITE,a); poly(x,[(0,-90),(170,-110),(170,100),(0,120)],(0.9,0.92,0.97),a)
    for i in range(4):
        poly(x,[(-140,-60+i*40),(-30,-50+i*40)],SOFT,a,fill=False,lw=4,close=False); poly(x,[(30,-50+i*40),(140,-60+i*40)],SOFT,a,fill=False,lw=4,close=False)
    poly(x,[(0,-90),(0,120)],NAVY2,a,fill=False,lw=4,close=False); x.restore()
def tablet(x,cx,cy,s,a,t):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    rrect(x,-170,-120,340,240,26,WHITE,a); rrect(x,-152,-102,304,204,12,(0.12,0.3,0.62),a)
    for i in range(3):
        pr=((t*0.8+i/3)%1); circle(x,40,10,10+pr*70,GOLD2,(1-pr)*a,fill=False,lw=4)
    circle(x,40,10,12,GOLD,a); rrect(x,-130,-80,90,60,10,GOLD,a*0.9); rrect(x,-130,0,90,60,10,(0.3,0.5,0.9),a*0.9); x.restore()
def paper(x,cx,cy,s,a):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    poly(x,[(-110,-150),(70,-150),(110,-110),(110,150),(-110,150)],WHITE,a)
    for i in range(6): poly(x,[(-80,-100+i*40),(lerp(80,20,i%2),-100+i*40)],SOFT,a,fill=False,lw=5,close=False)
    x.restore()
def phone(x,cx,cy,s,a):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    rrect(x,-95,-170,190,340,30,WHITE,a); rrect(x,-82,-145,164,280,14,(0.12,0.3,0.62),a)
    for r in range(3):
        for c in range(3): rrect(x,-66+c*48,-125+r*60,38,38,10,GOLD if (r+c)%3==0 else (0.35,0.55,0.95),a)
    circle(x,0,152,9,NAVY2,a); x.restore()
def morph_pair(x,t,t0,draw_old,draw_new,cx,cy,s,hold_end=None):
    """old object appears, flips into new at t0"""
    k=seg(t,t0-0.15,t0+0.45)
    if k<0.5:
        sx=1-2*k if k>0 else 1; x.save(); x.translate(cx,cy); x.scale(S_(sx),1); x.translate(-cx,-cy); draw_old(x,cx,cy,s,1); x.restore()
    else:
        sx=2*k-1; x.save(); x.translate(cx,cy); x.scale(S_(sx),1); x.translate(-cx,-cy); draw_new(x,cx,cy,s,1); x.restore()
        if k<1:
            for i in range(8):
                ang=i*math.pi/4; r=150*s+80*k; poly(x,star_pts(cx+r*math.cos(ang),cy+r*math.sin(ang),10*(1-k)+2,rot=t),GOLD2,1-k)

def top5(x,t,cur,k=1):
    xs=[320,160,0,-160,-320]; ny=-330
    for i in range(4): poly(x,[(xs[i]-44,ny),(xs[i+1]+44,ny)],GOLD if cur>i else SOFT,(0.9 if cur>i else 0.35)*k,fill=False,lw=5,close=False)
    for i in range(5): num_node(x,xs[i],ny,40,i+1,k,i==cur,1)
def pinnote(x,t,s0,s1):
    kn=back(seg(t,s0-0.3,s0+0.2)); kno=eio(seg(t,s1-0.15,s1+0.3))
    if kn>0 and kno<1:
        a=1-kno; x.save(); x.translate(0,20); x.rotate(-0.05); x.scale(S_(kn),S_(kn))
        rrect(x,-170,-160,340,320,16,(0,0,0),0.25*a); rrect(x,-170,-170,340,320,16,GOLD2,a)
        for i in range(3): rrect(x,-120,-60+i*60,240-i*50,14,7,NAVY2,0.5*a)
        x.restore()
        kp=eo(seg(t,s0,s0+0.35)); py=lerp(-480,-150,kp)
        circle(x,0,py,34,(0.85,0.2,0.25),a); circle(x,-10,py-10,10,WHITE,0.6*a); poly(x,[(0,py+30),(0,py+70)],SOFT,a,fill=False,lw=6,close=False)
def bar(x,y,label,v,col,a,k):
    blit(x,sprite(label,34,(255,255,255),b'Bold'),250,y,k,a)
    rrect(x,-300,y-20,460,40,20,CARD,a*k); rrect(x,-300+460*(1-v),y-20,460*v,40,20,col,a*k)

PARTS=[("الدور",0xe7fd,"أنت معلّم علوم للصف الخامس",GOLD),("المهمة",0xe2e6,"اكتب ١٠ أسئلة عن دورة الماء",(0.45,0.65,1.0)),("المستويات",0xe8e5,"من التذكّر إلى التحليل والتطبيق",GOLD2),("الشكل",0xe6b1,"اختيار من متعدد مع الإجابة",(0.85,0.9,1.0))]
def tag(x,label,col,cx,cy,k,a,fs=28):
    sp=sprite(label,fs,(14,32,80),b'Black'); w=sp['adv']+34; h=fs+20
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k)); rrect(x,-w/2,-h/2,w,h,h/2,col,a); blit(x,sp,0,-2,1,a); x.restore(); return w
def typed(x,sp,rx,cy,prog,a):
    """reveal sprite right-to-left, right edge at rx"""
    if prog<=0: return
    w=sp['adv']; x.save(); x.new_path(); x.rectangle(rx-w*prog-6,cy-40,w*prog+12,80); x.clip(); blit(x,sp,rx-w/2,cy,1,a); x.restore()
    if prog<1: rrect(x,rx-w*prog-10,cy-20,4,40,2,GOLD2,a*(0.5+0.5*math.sin(t_now[0]*12)))
t_now=[0]
def window(x,a,t):
    rrect(x,-410,-330,820,700,36,(0,0,0),0.25*a); rrect(x,-410,-340,820,700,36,(0.08,0.15,0.34),a)
    rrect(x,-410,-340,820,90,36,(0.12,0.24,0.52),a); rrect(x,-410,-290,820,40,0,(0.12,0.24,0.52),a)
    rrect(x,-410,-340,820,700,36,GOLD,a,fill=False,lw=3)
    icon_disc(x,0xf06c,350,-295,30,1,a,gold=True)
    blit(x,sprite("مساعد الذكاء الاصطناعي",30,(255,255,255),b'Bold'),180,-297,1,a)
    for j in range(3): circle(x,-370+j*28,-295,8,(0.4,0.5,0.75),a)

def cwin(x,a,t,x0=-410,y0=-340,w=820,h=700):
    rrect(x,x0,y0+10,w,h,36,(0,0,0),0.25*a); rrect(x,x0,y0,w,h,36,(0.08,0.15,0.34),a)
    rrect(x,x0,y0,w,90,36,(0.12,0.24,0.52),a); rrect(x,x0,y0+50,w,40,0,(0.12,0.24,0.52),a)
    rrect(x,x0,y0,w,h,36,GOLD,a,fill=False,lw=3)
    icon_disc(x,0xe65f,x0+w-60,y0+45,30,1,a,gold=True)
    blit(x,sprite("Claude",36,(255,255,255),b'Black',rtl=False),x0+w-150,y0+43,1,a)
    for j in range(3): circle(x,x0+40+j*28,y0+45,8,(0.4,0.5,0.75),a)
def game(x,cx,cy,s,a,t,vivid=0,timer=0,ans=1,score=30):
    if a<=0 or s<=0.01: return
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    g=cairo.LinearGradient(0,-300,0,300)
    c1=mix((0.1,0.2,0.45),(0.95,0.35,0.55),vivid); c2=mix((0.06,0.12,0.3),(0.98,0.6,0.2),vivid)
    g.add_color_stop_rgba(0,c1[0],c1[1],c1[2],a); g.add_color_stop_rgba(1,c2[0],c2[1],c2[2],a)
    x.new_path(); x.rectangle(-230,-300,460,600); x.set_source(g)
    x.save(); rrect(x,-230,-300,460,600,34,WHITE,0); x.new_path()
    r=34; x.arc(230-r,-300+r,r,-math.pi/2,0); x.arc(230-r,300-r,r,0,math.pi/2); x.arc(-230+r,300-r,r,math.pi/2,math.pi); x.arc(-230+r,-300+r,r,math.pi,1.5*math.pi); x.close_path(); x.clip()
    x.set_source(g); x.paint(); x.restore()
    rrect(x,-230,-300,460,600,34,WHITE,a*0.8,fill=False,lw=5)
    blit(x,mi(0xe838,40,(246,196,72)),150,-250,1,a)
    blit(x,sprite(''.join('٠١٢٣٤٥٦٧٨٩'[int(c)] for c in str(score)),36,(255,255,255),b'Black'),95,-252,1,a)
    blit(x,sprite("سؤال ٣ من ١٠",26,(220,230,255),b'Bold'),-100,-252,1,a)
    if timer>0:
        circle(x,-170,-180,34*timer,WHITE,a*0.25,fill=False,lw=6)
        x.new_path(); x.arc(-170,-180,34*timer,-math.pi/2,-math.pi/2+2*math.pi*(1-((t*0.2)%1))); x.set_line_width(6); rgba(GOLD2,a,x); x.stroke()
    rrect(x,-190,-150,380,120,22,WHITE,a)
    blit(x,sprite("١/٤ + ١/٤ = ؟",50,(14,32,80),b'Black'),0,-92,1,a)
    opts=["١/٢","٢/٨","١/٨","٢/٤"]
    for j,o in enumerate(opts):
        r_,q=j//2,j%2; px=100-q*200; py=20+r_*110
        ok=(j==0); sel=ans>0.5 and ok
        rrect(x,px-85,py-44,170,88,20,GOLD if sel else (1,1,1),a*(1 if sel else 0.22)); rrect(x,px-85,py-44,170,88,20,WHITE,a*0.7,fill=False,lw=3)
        blit(x,sprite(o,40,(14,32,80) if sel else (255,255,255),b'Black'),px,py-3,1,a)
    if ans>0.5:
        e=back(cl((ans-0.5)*2)); x.save(); x.translate(0,250); x.scale(S_(e),S_(e))
        rrect(x,-140,-36,280,72,36,WHITE,a); blit(x,sprite("أحسنت!",36,(14,32,80),b'Black'),20,-3,1,a); blit(x,mi(0xea65,40,(246,196,72)),-90,0,1,a); x.restore()
    x.restore()
def bez(p0,p1,p2,p3,u):
    v=1-u; return (v**3*p0[0]+3*v*v*u*p1[0]+3*v*u*u*p2[0]+u**3*p3[0], v**3*p0[1]+3*v*v*u*p1[1]+3*v*u*u*p2[1]+u**3*p3[1])
def taper(x,pts,w0,w1,col,a,k=1):
    n=len(pts); m=max(2,int(n*cl(k)))
    if m<2 or a<=0: return
    L=[];R=[]
    for i in range(m):
        p0=pts[max(0,i-1)]; p1=pts[min(n-1,i+1)]; dx,dy=p1[0]-p0[0],p1[1]-p0[1]; d=math.hypot(dx,dy) or 1
        nx,ny=-dy/d,dx/d; w=lerp(w0,w1,i/(n-1))/2
        L.append((pts[i][0]+nx*w,pts[i][1]+ny*w)); R.append((pts[i][0]-nx*w,pts[i][1]-ny*w))
    poly(x,L+R[::-1],col,a); circle(x,pts[m-1][0],pts[m-1][1],lerp(w0,w1,(m-1)/(n-1))/2,col,a)

RULE=[("٣","نقاط قوة",0xe838,GOLD),("٢","سؤالان للتأمل",0xe887,(0.6,0.75,1.0)),("١","هدف للتطوير",0xe8e1,(0.4,0.85,0.6))]
def plant(x,cx,cy,s,k,a,t):
    if k<=0: return
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    rrect(x,-70,0,140,90,20,(0.55,0.4,0.28),a); rrect(x,-82,-10,164,26,12,(0.65,0.48,0.32),a)
    sw=0.04*math.sin(t*1.5)
    x.rotate(sw)
    stem=[(0,-10),(10,-120*k),(-10,-240*k),(0,-330*k)]
    pts=[bez(*stem,u) for u in np.linspace(0,1,30)]
    taper(x,pts,18,6,(0.3,0.75,0.45),a,1)
    for j in range(4):
        kk=eo(cl(k*4-j*0.7))
        if kk<=0: continue
        u=0.3+j*0.2; px,py=bez(*stem,u); sd=1 if j%2==0 else -1
        L=[(px,py),(px+sd*50,py-40),(px+sd*110,py-30)]
        lp=[bez(L[0],L[1],L[1],L[2],uu) for uu in np.linspace(0,kk,15)]
        taper(x,lp+[],14,22,(0.35,0.82,0.5),a,1) if len(lp)>1 else None
        circle(x,px+sd*110*kk,py-30*kk,26*kk,(0.4,0.85,0.55),a)
    if k>=1: poly(x,star_pts(0,-350,26,rot=t),GOLD2,a)
    x.restore()
def rule_badge(x,cx,cy,i,k,a,active=False,big=1.0):
    if k<=0: return
    n,lab,ic,col=RULE[i]
    x.save(); x.translate(cx,cy); x.scale(S_(k*big),S_(k*big))
    if active: radial(x,0,0,170,col,0.45*a)
    rrect(x,-80,-80,160,160,32,col if active else CARD,a); rrect(x,-80,-80,160,160,32,col,a,fill=False,lw=5)
    blit(x,sprite(n,96,(14,32,80) if active else (255,255,255),b'Black'),0,-14,1,a)
    blit(x,mi(ic,34,(14,32,80) if active else col_to255(col)),0,52,1,a)
    x.restore()
def col_to255(c): return tuple(int(v*255) for v in c)
def bubble(x,cx,cy,w,h,k,a,txt=None,tp=1,col=WHITE,tail=1):
    if k<=0: return
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k))
    rrect(x,-w/2,-h/2,w,h,h/2.5,col,a); poly(x,[(tail*w*0.25,h/2-4),(tail*w*0.35,h/2+34),(tail*w*0.1,h/2-4)],col,a)
    if txt:
        sp=sprite(txt,34,(14,32,80),b'Black'); t_now[0]=t_now[0]; typed(x,sp,sp['adv']/2,-3,tp,a)
    x.restore()
def scene_1(x,t):
    s0,s1=ph(0)['start'],ph(1)['start']
    k=seg(t,s0-0.3,s0+0.3); ko=eio(seg(t,s1-0.15,s1+0.35))
    if k>0 and ko<1:
        a=eo(k)*(1-ko)
        icon_disc(x,0xe85d,170,-200,90,back(k),a,gold=True,glow=0.5)
        f=eio(seg(t,P[0]['words'][-2]['start']-0.4,P[0]['words'][-2]['start']+0.4))
        rrect(x,-330,40,230,300,18,(0.45,0.52,0.7),a); 
        for j in range(3): rrect(x,-315,60+j*95,200,80,10,(0.35,0.42,0.6),a); rrect(x,-240,90+j*95,50,12,6,WHITE,a*0.7)
        px,py=lerp(170,-215,f),lerp(-60,70,f); sc=lerp(1,0.4,f)
        rrect(x,px-70*sc,py-90*sc,140*sc,180*sc,10,WHITE,a*(1-0.6*f))
        kf=seg(t,P[0]['words'][-1]['start'],ph(0)['end']+0.2)
        if kf>0:
            glowline(x,partial([(-60,260),(360,260)],eo(kf)),SOFT,a,5)
            blit(x,sprite("لا تغيير",36,(200,210,235),b'Bold'),150,320,eo(kf),a)
    k=seg(t,s1-0.2,s1+0.3)
    if k>0:
        a=eo(k)
        km=back(seg(t,s1-0.1,s1+0.3)); kx=seg(t,P[1]['words'][1]['start']-0.1,P[1]['words'][1]['start']+0.4)
        if km>0: magnifier(x,200,-150,0.9*km*(1-0.3*kx),a*(1-0.5*kx)); ban(x,215,-135,150,kx,a,lw=12)
        kp=seg(t,P[1]['words'][-2]['start']-0.3,ph(1)['end']+0.4)
        plant(x,-160,250,1.0,eo(kp),a,t)
        if kp>0.3: person(x,-20,250,1.1,WHITE,a*eo(cl((kp-0.3)*3)))
def scene_2(x,t):
    s2=ph(2)['start']
    k=seg(t,s2-0.2,s2+0.3)
    if k<=0: return
    a=eo(k); ws=P[2]['words']
    pos=[(230,-40),(0,-40),(-230,-40)]
    nums_t=[s2+0.6,s2+1.0,s2+1.4]
    for i in range(3):
        kk=back(seg(t,nums_t[i]-0.1,nums_t[i]+0.3),2.0)
        act=t>=nums_t[i]
        rule_badge(x,pos[i][0],pos[i][1],i,kk,a,active=act,big=1.15)
        if kk>0.5: blit(x,sprite(RULE[i][1],32,(255,255,255),b'Bold'),pos[i][0],pos[i][1]+140,eo(kk),a)
    kh=back(seg(t,ph(2)['end']-0.6,ph(2)['end']))
    if kh>0:
        rrect(x,-260,230,520,90,45,WHITE,a*kh); blit(x,sprite("بعد الزيارة الصفية",36,(14,32,80),b'Black'),20,272,kh,a); blit(x,mi(0xf233,40,(246,196,72)),-200,275,kh,a)
def top321(x,t,cur,a):
    for i in range(3): rule_badge(x,(1-i)*130,-330,i,1,a,active=(i==cur),big=0.45)
def scene_3(x,t):
    t_now[0]=t
    s3,s4,s5=[ph(i)['start'] for i in (3,4,5)]
    cur=0 if t<s4-0.1 else 1
    top321(x,t,cur,1)
    k=seg(t,s3-0.2,s3+0.3); ko=eio(seg(t,s4-0.15,s4+0.3))
    if k>0 and ko<1:
        a=eo(k)*(1-ko)
        person(x,0,280,1.6,WHITE,a)
        for j in range(3):
            kk=back(seg(t,s3+0.4+j*0.35,s3+0.8+j*0.35)); px,py=(1-j)*230,-60+(abs(1-j))*40
            if kk<=0: continue
            x.save(); x.translate(px,py); x.scale(S_(kk),S_(kk))
            rrect(x,-95,-80,190,160,22,WHITE,a); poly(x,star_pts(0,-25,34,rot=-math.pi/2),GOLD,a)
            for q in range(2): rrect(x,-60,25+q*24,120-q*40,10,5,(0.75,0.8,0.9),a)
            x.restore()
            ck=seg(t,P[3]['words'][-2]['start']+j*0.15,P[3]['words'][-2]['start']+0.3+j*0.15)
            if ck>0: circle(x,px+80,py-70,20*back(ck),GOLD,a); check(x,px+80,py-71,0.55,1,NAVY1,a,lw=4)
    k=seg(t,s4-0.2,s4+0.3)
    if k>0:
        a=eo(k)
        person(x,-210,250,1.5,WHITE,a); person(x,210,250,1.5,GOLD,a)
        kx=back(seg(t,P[4]['words'][-4]['start']-0.1,P[4]['words'][-4]['start']+0.4)) if len(P[4]['words'])>4 else 0
        if kx>0 and t<s5:
            bubble(x,210,-60,300,110,kx,a,col=(0.8,0.84,0.92)); blit(x,sprite("افعل كذا…",34,(14,32,80),b'Black'),210,-63,kx,a)
            ban(x,210,-60,120,seg(t,P[4]['words'][-2]['start'],P[4]['words'][-2]['start']+0.4),a,lw=10)
        if t>=s5-0.1:
            q1=seg(t,s5,s5+1.2); q2=seg(t,P[5]['words'][3]['start'] if len(P[5]['words'])>3 else s5+1.4,ph(5)['end']-0.1)
            bubble(x,130,-150,440,100,back(seg(t,s5-0.1,s5+0.25)),a,"ما الذي لاحظته؟",eo(q1),col=WHITE,tail=1)
            bubble(x,-60,20,440,100,back(seg(t,s5+1.0,s5+1.35)),a,"ماذا ستغيّر؟",eo(q2),col=GOLD,tail=-1)
            kb=back(seg(t,ph(5)['end']-0.4,ph(5)['end']+0.1))
            if kb>0: icon_disc(x,0xe0f0,-210,90,40,kb,a,gold=True,glow=1)
def scene_4(x,t):
    s6,s7=ph(6)['start'],ph(7)['start']
    top321(x,t,2,1)
    k=seg(t,s6-0.2,s6+0.3); ko=eio(seg(t,s7-0.15,s7+0.3))
    if k>0 and ko<1:
        a=eo(k)*(1-ko); tx,ty=0,-40
        for i,(r,c) in enumerate(((170,WHITE),(125,CARD),(80,WHITE),(38,(0.4,0.85,0.6)))): circle(x,tx,ty,r*back(k),c,a)
        kh=seg(t,P[6]['words'][3]['start'] if len(P[6]['words'])>3 else s6+0.8,(P[6]['words'][3]['start'] if len(P[6]['words'])>3 else s6+0.8)+0.4)
        if kh>0:
            e=eo(kh); ax,ay=lerp(-420,tx,e),lerp(-300,ty,e); ang=math.atan2(ty+300,tx+420)
            arrow_shape(x,ax-160*math.cos(ang),ay-160*math.sin(ang),ax,ay,GOLD2,a,lw=8,head=32)
        kc=back(seg(t,P[6]['words'][-3]['start']-0.1,P[6]['words'][-3]['start']+0.4))
        if kc>0:
            rrect(x,-200,200,400,90,45,WHITE,a*kc); blit(x,mi(0xe878,44,(246,196,72)),-140,245,kc,a); blit(x,sprite("الأسبوع القادم",34,(14,32,80),b'Black'),30,243,kc,a)
    k=seg(t,s7-0.2,s7+0.3)
    if k>0:
        a=eo(k); R=210; cy=20
        nodes=[(0xe8b6,"زيارة"),(0xf233,"لقاء"),(0xe8e1,"هدف"),(0xe863,"متابعة")]
        rot=t*0.25
        x.new_path(); x.arc(0,cy,R,0,2*math.pi); x.set_line_width(6); x.set_dash([18,14],-t*40); rgba(GOLD,a*0.7,x); x.stroke(); x.set_dash([])
        for j,(ic,lab) in enumerate(nodes):
            ang=-math.pi/2+j*math.pi/2; px,py=R*math.cos(ang),cy+R*math.sin(ang)
            kk=back(seg(t,s7+j*0.2,s7+0.4+j*0.2))
            icon_disc(x,ic,px,py,58,kk,a,gold=(j==3),glow=0.5*(j==3))
            blit(x,sprite(lab,30,(255,255,255),b'Bold'),px,py+(90 if j!=0 else -95),kk,a)
        ka=seg(t,s7+0.8,ph(7)['end']+1)
        if ka>0:
            ang=-math.pi/2+(ka*2*math.pi)%(2*math.pi); circle(x,R*math.cos(ang),cy+R*math.sin(ang),14,GOLD2,a); radial(x,R*math.cos(ang),cy+R*math.sin(ang),60,GOLD,0.6*a)
def scene_5(x,t):
    s8,s9=ph(8)['start'],ph(9)['start']
    k=seg(t,s8-0.2,s8+0.3); ko=eio(seg(t,s9-0.15,s9+0.3))
    if k>0 and ko<1:
        a=eo(k)*(1-ko)
        g=back(seg(t,s8,s8+0.4)); icon_disc(x,0xe90e,200,-150,80,g,a); ban(x,200,-150,110,seg(t,P[8]['words'][-4]['start']-0.3,P[8]['words'][-4]['start']+0.2),a,lw=10)
        kh=back(seg(t,P[8]['words'][-2]['start']-0.2,P[8]['words'][-2]['start']+0.3))
        if kh>0:
            icon_disc(x,0xebcb,-150,-150,100,kh,a,gold=True,glow=1)
            person(x,-260,260,1.4,WHITE,a); person(x,-40,260,1.4,GOLD,a)
            glowline(x,partial([(-210,180),(-90,180)],eo(kh)),GOLD2,a,6)
    k=seg(t,s9-0.2,s9+0.4)
    if k>0:
        a=eo(k)
        for j in range(5):
            ang=-math.pi*0.9+j*0.45; kk=1-seg(t,P[9]['words'][-3]['start']-0.4+j*0.05,P[9]['words'][-3]['start']+j*0.05)
            if kk>0: blit(x,sprite("✕",40,(230,120,120),b'Black',rtl=False) if False else mi(0xe8b6,40,(200,210,235)),260*math.cos(ang),-60+200*math.sin(ang),kk,a*0.7)
        kp=seg(t,P[9]['words'][-2]['start']-0.2,ph(9)['end']+0.8)
        plant(x,0,180,1.3,eo(kp),a,t); person(x,-230,300,1.3,GOLD,a)
def scene_6(x,t):
    s10=ph(10)['start']
    fin=eio(seg(t,VEND+0.1,VEND+0.7))
    k=seg(t,s10-0.15,s10+0.4)
    if k>0 and fin<1:
        a=eo(k)*(1-fin)
        icon_disc(x,0xe80d,0,-80,120,back(k),a,gold=True,glow=1); blit(x,sprite("شارك",44,(246,196,72),b'Black'),0,80,back(k),a)
        for j,(ic,px,py) in enumerate(((0xe866,-240,-200),(0xe87d,240,-190),(0xe0b7,-230,120),(0xf233,250,140))):
            kk=back(seg(t,s10+0.5+j*0.2,s10+0.9+j*0.2)); icon_disc(x,ic,px,py+8*math.sin(t*3+j),44,kk,a,gold=(j%2==1))
        kd=seg(t,P[10]['words'][-1]['start']-0.4,VEND+1)
        if kd>0:
            for j in range(3): blit(x,mi(0xe5db,64,(246,196,72)),0,190+j*50+8*math.sin(t*5),1,a*((math.sin(t*5-j)+1)/2))
    if fin>0:
        a=fin*(1-eio(seg(t,OUTRO-0.3,OUTRO+0.2)))
        e0=eo(seg(t,VEND+0.1,VEND+0.6))
        blit(x,sprite("قاعدة ٣-٢-١",80,(246,196,72),b'Black',glow=(245,180,40)),0,-300+(1-e0)*30,1,a*e0)
        blit(x,sprite("بعد الزيارة الصفية",40,(200,210,235),b'Bold'),0,-205,1,a*e0)
        for i,(n,lab,ic,col) in enumerate(RULE):
            e=back(seg(t,VEND+0.5+i*0.3,VEND+0.9+i*0.3)); y=-80+i*150
            if e<=0: continue
            x.save(); x.translate(0,y); x.scale(S_(e),S_(e))
            rrect(x,-300,-58,600,116,58,CARD,a); rrect(x,-300,-58,600,116,58,col,a,fill=False,lw=4)
            circle(x,240,0,48,col,a); blit(x,sprite(n,56,(14,32,80),b'Black'),240,-6,1,a)
            blit(x,sprite(lab,44,(255,255,255),b'Black'),20,-4,1,a); blit(x,mi(ic,44,col_to255(col)),-240,0,1,a); x.restore()
SCENE_FN=[scene_1,scene_2,scene_3,scene_4,scene_5,scene_6]
def OVERLAY(x,t): pass
