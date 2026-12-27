# Reel v25: end of exams motivation — side energy battery, Instagram-safe card
import sys,os,math,subprocess,numpy as np,cairo
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__))+'/../v24code')
import reel24 as B
from reel24 import (R,W,H,FPS,cl,seg,eo,eio,back,lerp,circle,rrect,poly,radial,sprite,blit,mi,pop_ring,LBLUE,LGOLD,GOLD,
                    RAWWHITE,S_,G,sparkles,NAVY,RED,BLUEC,WT,text_line,card_frame,top_logo,bottom_handle,init)
from render import icon_disc,chip
from PIL import Image
from multiprocessing import Pool
TEMPO=1.08; OFF=1.0; VOICE_LEN=43.92/TEMPO
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.2; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=700
CXC=610   # content centre (left side holds the energy battery)
STARTS=[5.92,10.32,15.84,23.68,30.72,36.96]
BOUNDS=[T(s)-0.15 for s in STARTS]; TR=0.5
def tl(x,words,y,w0,t,**k): text_line(x,words,y,T(w0)-0.1,t,cx=CXC,**k)
# ---------- side energy battery ----------
LEVELS=[(0,0.08),(T(0.0),0.2),(T(4.32),0.38),(T(13.92),0.55),(T(20.36),0.72),(T(27.36),1.0)]
def level(t):
    v=0
    for t0,l in LEVELS:
        v=lerp(v,l,eio(seg(t,t0,t0+0.8))) if t>=t0 else v
    return v
def lerp3(a,b,k): return tuple(lerp(p,q,k) for p,q in zip(a,b))
def battery(x,t):
    a=eo(seg(t,0.6,1.4))*(1-eio(seg(t,OUTRO-0.3,OUTRO+0.2)))
    if a<=0: return
    x0,y0,w,h=86,500,64,940
    lv=level(t); full=lv>0.97
    rrect(x,x0+18,y0-24,28,30,8,LBLUE,a)
    rrect(x,x0,y0,w,h,30,(1,1,1,1),a); rrect(x,x0,y0,w,h,30,LBLUE,a,fill=False,lw=6)
    fh=(h-20)*lv
    if fh>2:
        g=cairo.LinearGradient(0,y0+h,0,y0); fk=eio(seg(t,LEVELS[-1][0]+0.4,LEVELS[-1][0]+1.0))
        g.add_color_stop_rgb(0,0.145,0.33,0.66); g.add_color_stop_rgb(1,0.45,0.72,1.0)
        g2=cairo.LinearGradient(0,y0+h,0,y0); g2.add_color_stop_rgba(0,0.93,0.62,0.12,fk); g2.add_color_stop_rgba(1,1.0,0.86,0.40,fk)
        x.save(); x.new_path(); rr=22; xx,yy,ww,hh=x0+10,y0+h-10-fh,w-20,fh
        x.arc(xx+ww-rr,yy+rr,rr,-math.pi/2,0) if hh>2*rr else x.move_to(xx+ww,yy); x.line_to(xx+ww,yy+hh-rr); x.arc(xx+ww-rr,yy+hh-rr,rr,0,math.pi/2); x.arc(xx+rr,yy+hh-rr,rr,math.pi/2,math.pi)
        x.line_to(xx,yy+rr); x.arc(xx+rr,yy+rr,rr,math.pi,1.5*math.pi) if hh>2*rr else x.line_to(xx,yy); x.close_path(); x.set_source(g); x.paint_with_alpha(a) if False else (x.clip(), x.paint_with_alpha(a), x.set_source(g2), x.paint_with_alpha(a)); x.restore()
        # moving shine
        sy=y0+h-10-((t*260)%max(fh,1))
        if sy>y0+h-10-fh: rrect(x,x0+14,sy,w-28,10,5,(1,1,1,1),0.35*a)
    # bolt + percentage
    blit(x,mi(0xea0b,46,(246,196,72) if not full else (255,255,254)),x0+w/2,y0+h-60 if lv<0.15 else y0+h-10-fh/2,1,a)
    blit(x,sprite(f"{int(round(lv*100))}٪".translate(str.maketrans('0123456789','٠١٢٣٤٥٦٧٨٩')),28,NAVY,b'Black'),x0+w/2,y0+h+42,1,a)
    blit(x,sprite("طاقتك",30,BLUEC,b'Black'),x0+w/2,y0-64,1,a)
    if full:
        k=seg(t,LEVELS[-1][0]+0.6,LEVELS[-1][0]+1.4); pop_ring(x,x0+w/2,y0+h/2,120,k,a)
        if t<LEVELS[-1][0]+2.5: sparkles(x,x0+w/2,y0+h/2,140,a*(1-seg(t,LEVELS[-1][0]+1.5,LEVELS[-1][0]+2.5)),t,6)
    # step markers ١٢٣
    for i,w_ in enumerate((10.32,15.84,23.68)):
        yy=y0+h*(1-[0.55,0.72,1.0][i])+ (18 if i==2 else 0)
        on=t>=T(w_)
        circle(x,x0+w+30,yy,20,LGOLD if on else (0.85,0.88,0.94,1),a)
        blit(x,sprite('١٢٣'[i],22,NAVY,b'Black'),x0+w+30,yy-2,1,a)
# ---------- scenes ----------
def confetti(x,t,t0,n=40):
    if t<t0 or t>t0+3: return
    rng=np.random.default_rng(5); lt=t-t0
    for i in range(n):
        ang=rng.uniform(-2.6,-0.5); v=rng.uniform(500,1100); px=CXC+math.cos(ang)*v*lt; py=700+math.sin(ang)*v*lt+500*lt*lt
        c=[LGOLD,LBLUE,(0.9,0.4,0.5,1),(0.3,0.75,0.55,1)][i%4]
        x.save(); x.translate(px,py); x.rotate(lt*6+i); rrect(x,-8,-4,16,8,2,c,1-seg(lt,2,3)); x.restore()
def scene0(x,t):
    k=back(seg(t,T(0)-0.2,T(0)+0.4))
    br=0.5+0.5*math.sin(2*math.pi*(t-T(2.16))/3.2-math.pi/2) if t>T(2.16) else 0
    ka=eo(seg(t,T(2.16),T(2.6)))*(1-eo(seg(t,T(4.2),T(4.6))))
    if ka>0:
        circle(x,CXC,700,lerp(200,300,br),(0.65,0.8,1.0,1),0.25*ka); circle(x,CXC,700,lerp(200,300,br),LBLUE,0.6*ka,fill=False,lw=4)
        blit(x,sprite("شهيق… زفير",34,BLUEC,b'Bold'),CXC,1000,1,ka)
    kt=back(seg(t,T(4.32)-0.1,T(4.32)+0.4))
    if kt<0.99:
        if k>0.01: icon_disc(x,0xe862,CXC,700,150,k,1-kt if kt>0 else 1,gold=False)
        ks=back(seg(t,T(0.56),T(0.56)+0.4),2.2)
        if ks>0 and kt<=0:
            x.save(); x.translate(CXC+120,820); x.rotate(-0.25); x.scale(S_(ks),S_(ks))
            rrect(x,-110,-42,220,84,14,(0.75,0.2,0.2,1),1,fill=False,lw=7); blit(x,sprite("انتهت!",48,RED,b'Black'),0,-4,1,1); x.restore()
    if kt>0:
        x.save(); x.translate(CXC,700); x.scale(S_(kt),S_(kt)); radial(x,0,0,320,GOLD,0.4); circle(x,0,0,160,LGOLD,1)
        blit(x,mi(0xea23,170,NAVY),0,0,1,1); x.restore(); pop_ring(x,CXC,700,190,seg(t,T(4.32),T(4.32)+0.6),1)
    confetti(x,t,T(0.56))
    out=eio(seg(t,T(2.0),T(2.3)))
    tl(x,["انتهت","الاختبارات!"],1150,0.0,t,size=96,key="انتهت",mark_t=T(0.6),out=out)
    if t>T(2.0):
        out2=eio(seg(t,T(4.1),T(4.3)))
        tl(x,["خذ","نفسًا","عميقًا…"],1150,2.16,t,size=88,out=out2)
        tl(x,["لقد","فعلتها!"],1150,4.32,t,size=104,key="فعلتها!",mark_t=T(4.84))
def scene1(x,t):
    kn=back(seg(t,T(8.72)-0.1,T(8.72)+0.4))
    icon_disc(x,0xe885,CXC,680,120,back(seg(t,T(5.92)-0.1,T(5.92)+0.4))*(1-eo(seg(t,T(8.5),T(8.8)))),1,gold=True)
    if kn>0:
        x.save(); x.translate(CXC,700); x.scale(S_(kn),S_(kn)); radial(x,0,0,330,GOLD,0.35); circle(x,0,0,170,LGOLD,1); circle(x,0,0,170,LBLUE,1,fill=False,lw=10)
        blit(x,sprite("٣",230,NAVY,b'Black'),0,-10,1,1); x.restore(); pop_ring(x,CXC,700,200,seg(t,T(8.72),T(8.72)+0.6),1)
    tl(x,["مهما","كانت","النتيجة…"],1110,5.92,t,size=84,key="النتيجة…",mark_t=T(6.92))
    tl(x,["تذكّر","٣","أشياء"],1240,8.0,t,size=84)
def head(x,t,n,w0):
    k=back(seg(t,T(w0)-0.1,T(w0)+0.35))
    if k<=0: return
    x.save(); x.translate(CXC,420); x.scale(S_(k),S_(k)); rrect(x,-110,-40,220,80,40,LBLUE,1)
    blit(x,sprite(["أولًا","ثانيًا","ثالثًا"][n],40,WT,b'Black'),0,-4,1,1); x.restore()
def scene2(x,t):
    head(x,t,0,10.32)
    kc=back(seg(t,T(11.44)-0.1,T(11.44)+0.35)); sh=eio(seg(t,T(13.92),T(14.5)))
    if kc>0:
        x.save(); x.translate(lerp(CXC,CXC+230,sh),lerp(720,640,sh)); s=kc*lerp(1,0.55,sh); x.scale(S_(s),S_(s))
        rrect(x,-160,-190,320,380,24,(1,1,1,1),1); rrect(x,-160,-190,320,380,24,(0.75,0.78,0.86,1),1,fill=False,lw=4)
        for j in range(4): rrect(x,-110,-130+j*36,lerp(220,140,j%2),12,6,(0.85,0.87,0.92,1),1)
        circle(x,0,90,78,(0.99,0.92,0.91,1),1); circle(x,0,90,78,(0.8,0.3,0.3,1),1,fill=False,lw=6)
        blit(x,sprite("٧٨",76,RED,b'Black'),0,84,1,1); x.restore()
    kh=back(seg(t,T(14.64)-0.2,T(14.64)+0.3))
    if kh>0:
        x.save(); x.translate(CXC-110,720); x.scale(S_(kh),S_(kh)); radial(x,0,0,300,GOLD,0.4)
        circle(x,0,0,170,LGOLD,1); blit(x,mi(0xe87d,150,(190,52,52)),0,-10,1,1); blit(x,sprite("أنت",40,NAVY,b'Black'),0,120,1,1); x.restore()
        pop_ring(x,CXC-110,720,200,seg(t,T(14.64),T(14.64)+0.6),1)
        poly(x,[(CXC+70,700),(CXC+120,700)],(0.08,0.18,0.42,1),kh,fill=False,lw=10,close=False); poly(x,[(CXC+70,735),(CXC+120,735)],(0.08,0.18,0.42,1),kh,fill=False,lw=10,close=False)
        poly(x,[(CXC+120,680),(CXC+70,755)],(0.75,0.2,0.2,1),kh,fill=False,lw=8,close=False)
    tl(x,["درجتك","رقم…"],1110,11.44,t,size=90)
    tl(x,["لا","تقيس","قيمتك"],1240,13.92,t,size=96,key="قيمتك",mark_t=T(14.7))
def scene3(x,t):
    head(x,t,1,15.84)
    icon_disc(x,0xea5c,CXC+250,640,70,back(seg(t,T(16.88),T(17.3))),1,gold=True)
    labs=[("ساعة",17.28),("ساعة",18.0),("صبر",19.68),("انضباط",20.36)]
    for j,(lab,w0) in enumerate(labs):
        k=seg(t,T(w0)-0.1,T(w0)+0.35)
        if k<=0: continue
        y=lerp(400,880-j*92,eo(k)); key=j>=2
        x.save(); x.translate(CXC-60+(j%2)*30,y)
        rrect(x,-170,-40,340,80,16,LGOLD if key else (0.88,0.91,0.98,1),1); rrect(x,-170,-40,340,80,16,LBLUE,1,fill=False,lw=4)
        blit(x,sprite(lab,40,NAVY,b'Black'),0,-4,1,1); x.restore()
    kc=back(seg(t,T(22.68)-0.1,T(22.68)+0.35))
    if kc>0:
        x.save(); x.translate(CXC+250,860); x.scale(S_(kc),S_(kc)); circle(x,0,0,62,(0.3,0.72,0.5,1),1); blit(x,mi(0xe5ca,80,WT),0,0,1,1); x.restore()
    tl(x,["كل","ساعة","مذاكرة"],1110,16.88,t,size=84,out=eio(seg(t,T(21.5),T(21.8))))
    tl(x,["بنت","فيك","صبرًا","وانضباطًا"],1240,18.96,t,size=80,key="صبرًا",mark_t=T(19.7),out=eio(seg(t,T(21.5),T(21.8))))
    if t>T(21.5): tl(x,["وهذا","لا","يضيع"],1180,21.6,t,size=104,key="يضيع",mark_t=T(22.7))
def scene4(x,t):
    head(x,t,2,23.68)
    km=back(seg(t,T(24.8)-0.1,T(24.8)+0.35))*(1-eo(seg(t,T(27.2),T(27.6))))
    if km>0:
        icon_disc(x,0xef44,CXC,700,140,km,1)
    ks=back(seg(t,T(28.8)-0.1,T(28.8)+0.5))
    kb=back(seg(t,T(27.36)-0.1,T(27.36)+0.4))*(1-eio(seg(t,T(28.6),T(28.9))))
    if kb>0:
        x.save(); x.translate(CXC,700); x.scale(S_(kb),S_(kb)); circle(x,0,0,150,LBLUE,1); blit(x,mi(0xe1a3,170,(246,196,72)),0,0,1,1); x.restore()
    if ks>0:
        x.save(); x.translate(CXC,760); x.scale(S_(ks),S_(ks)); radial(x,0,-60,380,GOLD,0.5)
        for i in range(12):
            ang=math.pi+i*math.pi/11; r0=190; r1=240+10*math.sin(t*5+i)
            poly(x,[(r0*math.cos(ang),-40+r0*math.sin(ang)),(r1*math.cos(ang),-40+r1*math.sin(ang))],LGOLD,1,fill=False,lw=10,close=False)
        x.new_path(); x.arc(0,-40,160,math.pi,2*math.pi); x.close_path(); x.set_source_rgb(0.95,0.78,0.30); x.fill()
        rrect(x,-260,-40,520,12,6,LBLUE,1); x.restore()
    out=eio(seg(t,T(27.2),T(27.5)))
    tl(x,["الراحة","ليست","كسلًا"],1180,24.8,t,size=100,key="ليست",keycol=RED,mark_t=T(25.9),out=out)
    if t>T(27.2):
        tl(x,["اشحن","طاقتك…"],1110,27.36,t,size=92,key="طاقتك…",mark_t=T(27.9))
        tl(x,["فالقادم","أجمل"],1240,28.8,t,size=100,key="أجمل",mark_t=T(29.7))
def scene5(x,t):
    for j,(code,lab,w0) in enumerate(((0xe80c,"المعلّمون",30.72),(0xf1a2,"الأهل",31.72))):
        k=back(seg(t,T(w0)-0.1,T(w0)+0.35)); cx=CXC+(1-2*j)*170
        icon_disc(x,code,cx,640,95,k,1,gold=(j==0))
        if k>0: blit(x,sprite(lab,40,NAVY,b'Black'),cx,780,1,cl(k))
    kb=back(seg(t,T(32.8)-0.1,T(32.8)+0.4),1.4)
    if kb>0:
        x.save(); x.translate(CXC,900); x.scale(S_(kb),S_(kb))
        rrect(x,-170,-55,340,110,55,LGOLD,1); poly(x,[(-40,50),(-70,100),(10,50)],LGOLD,1)
        blit(x,sprite("شكرًا",52,NAVY,b'Black'),20,-4,1,1); blit(x,mi(0xe87d,46,(190,52,52)),-110,0,1,1); x.restore()
        pop_ring(x,CXC,900,200,seg(t,T(33.44),T(33.44)+0.6),1)
    tl(x,["كلمة","شكر","اليوم…"],1110,32.8,t,size=88,key="شكر",mark_t=T(33.5))
    tl(x,["تصنع","دافعية","الغد"],1240,34.64,t,size=88,key="دافعية",mark_t=T(35.3))
def scene6(x,t):
    ks=back(seg(t,T(36.96)-0.1,T(36.96)+0.4))
    icon_disc(x,0xe163,CXC,600,100,ks,1)
    pop_ring(x,CXC,600,130,seg(t,T(36.96),T(36.96)+0.6),1)
    tl(x,["أرسله","لشخص","تعب","هذا","الفصل"],790,36.96,t,size=64,key="تعب",mark_t=T(38.9))
    kq=back(seg(t,T(40.56)-0.1,T(40.56)+0.45),1.3)
    if kq>0:
        x.save(); x.translate(CXC,1100); x.scale(S_(kq),S_(kq))
        rrect(x,-360,-150,720,300,50,LBLUE,1); poly(x,[(-220,140),(-260,220),(-150,140)],LBLUE,1)
        blit(x,sprite("اكتب له في التعليقات:",38,(246,196,72),b'Bold'),0,-85,1,1); x.restore()
        kf=back(seg(t,T(42.64)-0.1,T(42.64)+0.45),2.0)
        if kf>0:
            x.save(); x.translate(CXC,1130); x.scale(S_(kf),S_(kf)); blit(x,sprite("فخورٌ بك",100,WT,b'Black'),30,0,1,1)
            blit(x,mi(0xe87d,80,(246,196,72)),-235,4,1,1); x.restore()
            if t>T(42.9): sparkles(x,CXC,1130,380,eo(seg(t,T(42.9),T(43.5))),t,10)
SCENES=[scene0,scene1,scene2,scene3,scene4,scene5,scene6]
def draw(x,t):
    fin=eio(seg(t,OUTRO-0.3,OUTRO+0.2))
    if fin>=1: return
    si=sum(1 for b in BOUNDS if t>=b); b=BOUNDS[si-1] if si>0 else -9
    if si>0 and t<b+TR:
        e=eio((t-b)/TR)
        x.push_group(); SCENES[si-1](x,t); A=x.pop_group(); x.push_group(); SCENES[si](x,t); Bp=x.pop_group()
        x.save(); x.translate(-W*0.35*e,0); x.set_source(A); x.paint_with_alpha((1-e)*(1-fin)); x.restore()
        x.save(); x.translate(W*(1-e),0); x.set_source(Bp); x.paint_with_alpha(1-fin); x.restore()
    else:
        x.push_group(); SCENES[si](x,t); A=x.pop_group(); x.set_source(A); x.paint_with_alpha(1-fin)
def frame(fi):
    t=fi/FPS; R.FT[0]=t
    surf=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); x=cairo.Context(surf); x.set_antialias(cairo.ANTIALIAS_BEST)
    R.background(x,t); card_frame(x,t)
    x.save(); x.new_path(); x.rectangle(200,B.CY0+6,B.CX1-206,B.CY1-B.CY0-12); x.clip(); x.translate(CXC,1005); x.scale(1.08,1.08); x.translate(-CXC,-880); draw(x,t); x.restore()
    battery(x,t); top_logo(x,t); bottom_handle(x,t); R.outro(x,t)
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
    with Pool(4,initializer=init) as pool:
        for b in pool.imap(frame,range(NF),chunksize=4): p.stdin.write(b)
    p.stdin.close(); p.wait()
