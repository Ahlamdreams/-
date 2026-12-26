import sys,os,math,subprocess,numpy as np,cairo
sys.path.insert(0,'/tmp/claude-0/s/399098779134/scratchpad/v22code')
os.environ['STYLE']='minimal'
import render as R
from render import *
from multiprocessing import Pool
DURS=7.5
WH=L4((1,1,1)); INK=L4((0.1,0.14,0.3))
def hand(x,cx,cy,s,a,press=0.0,rot=-0.45):
    if a<=0: return
    x.save(); x.translate(cx,cy); x.rotate(rot); sc=s*(1-0.1*press); x.scale(sc,sc)
    rrect(x,-40+8,96,120,130,44,(0,0,0),0.12*a)
    for (x0,y0,w,h) in ((-20,0,40,140),(-44,90,118,130)):
        rrect(x,x0,y0,w,h,20 if h==140 else 44,WH,a); rrect(x,x0,y0,w,h,20 if h==140 else 44,INK,a,fill=False,lw=4)
    for j in range(3): rrect(x,22+j*0,104+j*34,52,30,15,WH,a); rrect(x,22,104+j*34,52,30,15,INK,a,fill=False,lw=3)
    rrect(x,-20,0,40,100,20,WH,a); 
    poly(x,[(-20,60),(-20,100)],INK,a,fill=False,lw=4,close=False); poly(x,[(20,40),(20,100)],INK,a,fill=False,lw=4,close=False)
    x.new_path(); x.arc(0,20,20,math.pi,2*math.pi); x.set_line_width(4); rgba(INK,a,x); x.stroke()
    x.restore()
def ripple(x,cx,cy,k,a):
    if 0<k<1: circle(x,cx,cy,20+60*eo(k),LGOLD,a*(1-k),fill=False,lw=6)
def hidden_list(x,a,t,kpop):
    wa_phone(x,a); rrect(x,-244,-444,488,828,46,WA_HDR,a)
    blit(x,sprite("واتساب",40,(0,168,132),b'Black'),130,-386,1,a)
    rrect(x,-224,-344,448,52,26,L4((0.94,0.95,0.95)),a)
    for j in range(6):
        y=-240+j*92; circle(x,190,y,32,L4((0.86,0.88,0.92)),a)
        rrect(x,-40,y-20,190,16,8,L4((0.86,0.88,0.92)),a); rrect(x,10,y+8,140,12,6,L4((0.91,0.92,0.95)),a)
    rrect(x,-244,300,488,84,0,WA_HDR,a)
    for j in range(4): circle(x,180-j*120,334,14,L4((0.8,0.82,0.86)),a)
    rrect(x,-215,190,86,86,24,WA_G,a); blit(x,mi(0xe266,42,(255,255,254)),-172,233,1,a)
    kk=back(kpop)
    for j in range(2):
        pr=((t*0.9+j/2)%1); circle(x,-172,120,44+pr*50,LGOLD,(1-pr)*0.6*a,fill=False,lw=4)
    fluffy(x,-172,120,42*kk,a,t,ring_=False); circle(x,-172,120,42*kk,WH,a,fill=False,lw=4)
def chat_bg(x,a,t,typing=0,inp=None,prog=0):
    wa_phone(x,a); wa_wall(x,a,t); wa_header(x,a,t,typing); wa_input(x,a,t,inp,prog)
def label(x,txt,cx,cy,k,a):
    if k<=0: return
    sp=sprite(txt,40,(255,255,254),b'Black'); w=sp['adv']+60
    x.save(); x.translate(cx,cy); x.scale(S_(back(k)),S_(back(k))); rrect(x,-w/2,-36,w,72,36,LBLUE,a); blit(x,sp,0,-3,1,a); x.restore()
# ---------- concept 1: chat bubbles + continuous camera + finger ----------
def c1(x,t):
    x.save(); x.translate(540,700)
    if t<2.3:
        z=eio(seg(t,1.4,2.3)); s=lerp(1.0,3.2,z); fx,fy=-172,120
        x.translate(-fx*(s-1)*0+0,0); x.scale(s,s); x.translate(-fx*z*0.95,-fy*z*0.95)
        hidden_list(x,1-0.0*z,t,seg(t,0.2,0.7))
        p=seg(t,0.8,1.2); hand(x,lerp(60,-150,eo(seg(t,0.4,1.0))),lerp(420,150,eo(seg(t,0.4,1.0))),0.9,1-z,press=math.sin(math.pi*p))
        ripple(x,-172,120,seg(t,1.0,1.5),1-z)
    else:
        z=1-eio(seg(t,2.3,2.9)); s=lerp(1,1.6,z)
        zr=eio(seg(t,6.3,7.3)); s2=lerp(1,1.35,zr)
        x.scale(s*s2,s*s2); x.translate(0,-zr*60)
        typing=1 if 4.6<t<5.3 else 0
        chat_bg(x,1,t,typing,"نظّم أسبوعي" if t<4.15 else None,seg(t,3.3,4.0))
        x.save(); x.new_path(); x.rectangle(-244,-328,488,636); x.clip()
        k1=back(seg(t,2.6,3.0))
        if k1>0:
            x.save(); x.translate(-218,-300); x.scale(S_(k1),S_(k1)); wa_bubble(x,'in',0,0,400,96,1)
            blit(x,sprite("أهلًا! أنا Muse 👋".replace(' 👋',''),28,WA_TXT,b'Black'),380-sprite("أهلًا! أنا Muse",28,WA_TXT,b'Black')['adv']/2,30,1,1)
            blit(x,sprite("وكيلك الذكي… جرّب أحد الأوامر",24,WA_TXT,b'Regular'),380-sprite("وكيلك الذكي… جرّب أحد الأوامر",24,WA_TXT,b'Regular')['adv']/2,66,1,1); x.restore()
        ks=eo(seg(t,4.1,4.4))
        if ks>0:
            sp=sprite("نظّم أسبوعي",30,WA_TXT,b'Bold'); w_=sp['adv']+110; y0=-180+lerp(40,0,ks)
            wa_bubble(x,'out',218-w_,y0,w_,62,ks); blit(x,sp,218-w_/2+20,y0+28,1,ks); ticks(x,218-w_+82,y0+44,ks,blue=t>4.8)
        if 4.6<t<5.3:
            wa_bubble(x,'in',-218,-90,110,56,1)
            for j in range(3): circle(x,-188+j*25,-62,7,L4((0.6,0.62,0.65)),0.4+0.6*abs(math.sin(t*8-j)))
        kr=seg(t,5.3,5.7)
        if kr>0:
            k=back(kr); x.save(); x.translate(-218,-90); x.scale(S_(k),S_(k)); wa_bubble(x,'in',0,0,436,330,1)
            rs=sprite(REPLY[0],26,WA_TXT,b'Bold'); blit(x,rs,410-rs['adv']/2,34,1,1)
            x.save(); x.translate(218,150); x.scale(0.6,0.6); result(x,0,1,1,t,5.5); x.restore(); x.restore()
        x.restore()
        # finger typing + send
        hk=seg(t,3.0,3.3)*(1-seg(t,4.4,4.8))
        if hk>0:
            tap=abs(math.sin(t*14)) if t<4.0 else 0
            px=lerp(60,200,eo(seg(t,3.9,4.1))); py=lerp(360,350,eo(seg(t,3.9,4.1)))
            hand(x,px,py+30*(1-hk),0.75,hk,press=tap if t<4.0 else math.sin(math.pi*seg(t,4.0,4.3)))
        ripple(x,200,348,seg(t,4.05,4.5),1)
    x.restore()
    label(x,"١. الكلام فقاعات + لقطة متصلة + إصبع",540,1340,seg(t,0.2,0.6),1)
# ---------- concept 2: teacher's day + notifications ----------
def teacher(x,cx,cy,s,a,t,happy=0):
    x.save(); x.translate(cx,cy); x.scale(s,s)
    rrect(x,-230,120,460,26,8,L4((0.55,0.4,0.28)),a); rrect(x,-200,146,20,160,6,L4((0.55,0.4,0.28)),a); rrect(x,180,146,20,160,6,L4((0.55,0.4,0.28)),a)
    # body + hijab-like head shape
    x.new_path(); x.move_to(-90,120); x.curve_to(-90,-10,90,-10,90,120); x.close_path(); rgba(L4((0.15,0.33,0.66)),a,x); x.fill()
    circle(x,0,-60,62,L4((0.12,0.22,0.45)),a); circle(x,0,-50,44,L4((0.96,0.84,0.72)),a)
    for sg in (-1,1): circle(x,sg*15,-56,5,INK,a)
    x.new_path()
    if happy>0.5: x.arc(0,-40,14,0.15*math.pi,0.85*math.pi)
    else: x.arc(0,-26,12,1.15*math.pi,1.85*math.pi)
    x.set_line_width(4); rgba(INK,a,x); x.stroke()
    # papers pile
    n=int(6*(1-happy))
    for j in range(n): rrect(x,90+j*3,100-j*14,110,14,3,L4((1,1,1)),a); rrect(x,90+j*3,100-j*14,110,14,3,L4((0.75,0.78,0.85)),a,fill=False,lw=2)
    if happy<0.5:
        for j in range(3): poly(x,[(-70-j*14,-120+j*6),(-90-j*14,-140+j*6)],L4((0.85,0.3,0.3)),a,fill=False,lw=4,close=False)
    else:
        for j in range(5): poly(x,star_pts(-110+j*55,-150+12*math.sin(t*4+j),12,rot=t+j),LGOLD,a)
    x.restore()
def notif(x,cy,k,a,title,body):
    if k<=0: return
    y=lerp(-260,cy,eo(k))
    rrect(x,70,y-70+8,940,150,34,(0,0,0),0.1*a); rrect(x,70,y-70,940,150,34,WH,a)
    fluffy(x,930,y+5,40,a,0,ring_=False)
    blit(x,sprite("Muse · الآن",24,WA_GRAY,b'Regular'),780,y-34,1,a)
    blit(x,sprite(title,32,WA_TXT,b'Black'),860-sprite(title,32,WA_TXT,b'Black')['adv']/2,y+4,1,a)
    blit(x,sprite(body,28,WA_TXT,b'Regular'),860-sprite(body,28,WA_TXT,b'Regular')['adv']/2,y+44,1,a)
def c2(x,t):
    ph_=0 if t<3.9 else 1
    lt=t if ph_==0 else t-3.9
    times=[("٧:٠٠ ص",0xe430,"الصباح: مواعيد متراكمة"),("١٢:٠٠ م",0xe8b5,"الظهر: اجتماع أولياء الأمور")]
    tm,ic,cap=times[ph_]
    k=eo(seg(lt,0,0.4)); fo=eio(seg(t,3.6,3.9)) if ph_==0 else 0
    a=k*(1-fo)
    icon_disc(x,ic,540,250,56,back(seg(lt,0,0.4)),a,gold=True)
    blit(x,sprite(tm,56,(14,32,80),b'Black'),540,345,1,a)
    happy=seg(lt,2.2,2.5)
    teacher(x,540,820,1.25,a,t,happy)
    blit(x,sprite(cap,40,(14,32,80),b'Bold'),540,1250,1,a*seg(lt,0.2,0.6))
    if ph_==0: notif(x,520,seg(lt,1.4,1.9)*(1-seg(lt,3.3,3.6)),a,"جهّزت جدول أسبوعك ✔".replace(' ✔',''),"مرتّب حسب الأولوية")
    else: notif(x,520,seg(lt,1.4,1.9),a,"الاستطلاع جاهز في القروب","٣ خيارات لموعد الاجتماع")
    label(x,"٢. قصة يوم معلّمة + إشعارات",540,1400,seg(t,0.2,0.6),1)
# ---------- concept 3: before / after + one big word ----------
def c3(x,t):
    k=eo(seg(t,0,0.5))
    # split
    rrect(x,540,200,500,980,30,L4((0.95,0.93,0.92)),k); rrect(x,40,200,500,980,30,L4((0.93,0.96,0.99)),k)
    poly(x,[(540,200),(540,1180)],LGOLD,k,fill=False,lw=5,close=False)
    blit(x,sprite("قبل",46,(160,60,60),b'Black'),790,260,1,k); blit(x,sprite("بعد",46,(37,84,169),b'Black'),290,260,1,k)
    # before: paper + clock spinning + hand writing
    clock(x,790,420,70,t*4,k)
    poly(x,[(680,610),(860,610),(900,650),(900,910),(680,910)],L4((1,1,1)),k); poly(x,[(680,610),(860,610),(900,650),(900,910),(680,910)],L4((0.75,0.78,0.85)),k,fill=False,lw=3)
    for j in range(5):
        L_=lerp(0,150,cl(t*0.25-j*0.15)); poly(x,[(870,660+j*40),(870-L_,660+j*40)],L4((0.3,0.35,0.5)),k,fill=False,lw=4,close=False)
    hand(x,860-cl(t*0.25)*150+6*math.sin(t*12),700+40*int(cl(t*0.25)*5)+40,0.55,k,rot=0.3)
    blit(x,sprite("٣٠ دقيقة…",36,(160,60,60),b'Bold'),790,1060,1,k*seg(t,1,1.4))
    # after: phone with one command and instant poll
    x.save(); x.translate(290,700); x.scale(0.82,0.82)
    chat_bg(x,k,t,0,None,0)
    ks=eo(seg(t,1.2,1.5))
    if ks>0:
        sp=sprite("جهّز استطلاعًا",30,WA_TXT,b'Bold'); w_=sp['adv']+110
        wa_bubble(x,'out',218-w_,-280,w_,62,ks); blit(x,sp,218-w_/2+20,-252,1,ks); ticks(x,218-w_+82,-236,ks)
    kr=seg(t,1.8,2.2)
    if kr>0:
        kk=back(kr); x.save(); x.translate(-218,-190); x.scale(S_(kk),S_(kk)); wa_bubble(x,'in',0,0,436,300,1)
        x.save(); x.translate(218,110); x.scale(0.6,0.6); result(x,1,1,1,t,2.0); x.restore(); x.restore()
    x.restore()
    blit(x,sprite("١٠ ثوانٍ ✔".replace(' ✔',''),36,(37,84,169),b'Bold'),290,1060,1,k*seg(t,2.5,2.9))
    # big words one at a time
    words=[("قبل",3.6),("بعد",4.6),("أمر واحد!",5.6)]
    for j,(w,t0) in enumerate(words):
        t1=words[j+1][1] if j+1<len(words) else 9
        kk=seg(t,t0,t0+0.25); ko=seg(t,t1-0.15,t1)
        if kk>0 and ko<1:
            s=lerp(1.6,1,eo(kk))*(1+0.04*math.sin(t*20)*(1-kk)); col=(37,84,169) if j==2 else (14,32,80)
            rrect(x,140,1250,800,170,40,WH,0.9*(1-ko)); blit(x,sprite(w,120,col,b'Black'),540,1330,s,1-ko)
    label(x,"٣. قبل وبعد + كلمة واحدة كبيرة",540,1500,seg(t,0.2,0.6),1)
# ---------- concept 4: story cards + callouts ----------
CARD4=[("نظّم أسبوعي",0xebcc,0),("جهّز استطلاعًا",0xe801,1),("اكتب تذكيرًا",0xe7f4,2)]
def c4(x,t):
    for idx in range(2,-1,-1):
        lab,ic,ri=CARD4[idx]; t_sw=2.8+idx*2.4
        sw=eio(seg(t,t_sw,t_sw+0.5)) if idx<2 else 0
        depth=idx-min(2,sum(1 for j in range(idx) if t>2.8+j*2.4+0.3))
        if sw>=1: continue
        sc=lerp(1,0.92,min(depth,2)/1.0*0.5); dy=depth*34
        x.save(); x.translate(540-sw*900,700+dy); x.rotate(-sw*0.35); x.scale(sc,sc)
        rrect(x,-380,-470,760,940,48,(0,0,0),0.08); rrect(x,-380,-480,760,940,48,WH,1); rrect(x,-380,-480,760,940,48,LGOLD if depth==0 else L4((0.88,0.9,0.95)),1,fill=False,lw=5)
        icon_disc(x,ic,0,-340,70,1,1,gold=True)
        blit(x,sprite(f"«{lab}»",56,(14,32,80),b'Black'),0,-210,1,1)
        # mock input
        rrect(x,-300,-140,600,80,40,L4((0.95,0.96,0.98)),1); blit(x,sprite(lab,30,WA_TXT,b'Regular'),120,-102,1,1); circle(x,250,-100,30,WA_G,1); blit(x,mi(0xe163,30,(255,255,254)),250,-100,1,1)
        x.save(); x.translate(0,130); x.scale(0.75,0.75); result(x,ri,1,1,t,0.5+idx*2.4); x.restore()
        if depth==0:
            lt=t-(idx*2.4)
            for j,(txt,ax,ay,lx,ly) in enumerate((("اكتب الأمر هنا",150,-60,230,0),("النتيجة خلال ثوانٍ",-250,140,-180,400))):
                kk=seg(lt,0.8+j*0.5,1.2+j*0.5)
                if kk>0:
                    glowline(x,partial([(ax,ay),(lx,ly)],eo(kk)),LBLUE,1,3)
                    sp=sprite(txt,30,(255,255,254),b'Bold'); w=sp['adv']+40
                    rrect(x,lx-w/2,ly-30,w,60,30,LBLUE,eo(kk)); blit(x,sp,lx,ly-2,1,eo(kk))
        x.restore()
    for idx in range(2):
        t_sw=2.8+idx*2.4; hk=seg(t,t_sw-0.5,t_sw-0.2)*(1-seg(t,t_sw+0.4,t_sw+0.6))
        if hk>0: hand(x,lerp(800,300,eo(seg(t,t_sw-0.1,t_sw+0.4))),1000,0.9,hk,press=0.6,rot=-0.2)
    label(x,"٤. بطاقات تُسحب + ملصقات توضيحية",540,1340,seg(t,0.2,0.6),1)
CON=[c1,c2,c3,c4]
def frame(arg):
    ci,fi=arg; t=fi/30
    surf=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); x=cairo.Context(surf); x.set_antialias(cairo.ANTIALIAS_BEST)
    R.FT[0]=t; background(x,t+10); CON[ci](x,t); logo_frame(x,t+10); footer(x,t+10); corner_logo(x,t+10)
    fade=eo(seg(t,0,0.3))*(1-eio(seg(t,DURS-0.4,DURS)))
    if fade<1: fc=G['bgc']; x.set_source_rgba(fc[0],fc[1],fc[2],1-fade); x.paint()
    surf.flush(); a=np.ndarray((H,W,4),np.uint8,surf.get_data()); return a[...,[2,1,0]].tobytes()
def init2():
    R.init()
if __name__=='__main__':
    ci=int(sys.argv[1]); out=sys.argv[2]
    if len(sys.argv)>3:
        init2(); from PIL import Image
        for tt in sys.argv[3].split(','): Image.frombytes('RGB',(W,H),frame((ci,int(float(tt)*30)))).save(f"{out}_{tt}.png")
        sys.exit()
    NFm=int(DURS*30)
    p=subprocess.Popen(['ffmpeg','-y','-loglevel','error','-f','rawvideo','-pix_fmt','rgb24','-s',f'{W}x{H}','-r','30','-i','-','-c:v','libx264','-preset','medium','-crf','20','-pix_fmt','yuv420p',out],stdin=subprocess.PIPE)
    with Pool(4,initializer=init2) as pool:
        for b in pool.imap(frame,[(ci,f) for f in range(NFm)],chunksize=4): p.stdin.write(b)
    p.stdin.close(); p.wait()
