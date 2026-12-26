# Reel v24: "لا تقل… بل قل" — Instagram safe-zone layout
import sys,os,math,subprocess,wave,numpy as np,cairo
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__))+'/../v23code')
os.environ.setdefault('STYLE','minimal')
import render as R
from render import (W,H,FPS,cl,seg,eo,eio,back,lerp,mix,circle,rrect,poly,partial,arcp,radial,sprite,blit,mi,
                    pop_ring,bulb,LBLUE,LGOLD,GOLD,WHITE,RAWWHITE,S_,G,logo_surface,social_row,glowline,sparkles,grain)
from PIL import Image
from multiprocessing import Pool
ROOT=os.path.dirname(os.path.abspath(__file__))+'/..'
TEMPO=1.1; OFF=1.0; VOICE_LEN=43.42
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.0; DUR=OUTRO+4.4; NF=int(DUR*FPS)
R.OFF=OFF; R.VEND=VEND; R.OUTRO=OUTRO; R.DUR=DUR; R.NF=NF
NAVY=(14,32,80); RED=(190,52,52); BLUEC=(37,84,169); WT=(255,255,254)
# safe card (inside Instagram 3:4 grid crop and away from UI overlays)
CX0,CY0,CX1,CY1,CR=38,150,1042,1730,60
CSC=1.16; CYC=985
# ---- timing (seconds in the voice) ----
PAIRS=[  # la, bad, bal, good, end
 dict(t=(9.6,10.64,11.76,12.8,15.12), bad="ركّز!", good=[["ما","الذي","لفت"],["انتباهك","هنا؟"]], key="انتباهك"),
 dict(t=(15.2,16.4,17.68,18.72,22.08), bad="هذا سهل", good=[["هذا","يحتاج","تفكيرًا…"],["وأنت","قادر"]], key="قادر"),
 dict(t=(22.16,23.4,24.16,25.12,28.56), bad="خطأ!", good=[["فكرة","قريبة…"],["ماذا","لو","جرّبنا","هكذا؟"]], key="قريبة…"),
 dict(t=(28.64,29.76,31.04,32.0,34.32), bad="هل فهمتم؟", good=[["اشرح","لزميلك"],["ما","فهمته"]], key="لزميلك"),
 dict(t=(34.4,35.48,36.8,37.76,39.68), bad="أنت ذكي", good=[["أعجبني"],["إصرارك"]], key="إصرارك"),
]
CTA=dict(save=39.8,send=40.96,write=43.92,q=45.0)
BOUNDS=[T(p['t'][0])-0.15 for p in PAIRS]+[T(CTA['save'])-0.15]   # scene starts (after hook)
TR=0.5
MAXW=740
# ---------- text helpers (style D: whole line rises as one block + highlighter sweep) ----------
def line_layout(words,size,col,keycol=None,key=None,cx=540,weight=b'Black'):
    sps=[sprite(w,size,(keycol if (key and w==key) else col),weight) for w in words]
    gap=size*0.32; tot=sum(s['adv'] for s in sps)+gap*(len(sps)-1); xr=cx+tot/2; out=[]
    for w,s in zip(words,sps): out.append((w,s,xr-s['adv']/2)); xr-=s['adv']+gap
    return out,tot
def text_line(x,words,y,t0,t,size=84,col=NAVY,key=None,keycol=BLUEC,mark_t=None,out=0.0,cx=540):
    k=eo(seg(t,t0,t0+0.45))
    if k<=0: return
    dy=lerp(46,0,k); a=k*(1-out)
    lay,tot=line_layout(words,size,col,keycol,key,cx)
    if tot>MAXW:
        size=int(size*MAXW/tot); lay,tot=line_layout(words,size,col,keycol,key,cx)
    if key and mark_t is not None:
        km=eio(seg(t,mark_t,mark_t+0.5))
        for w,s,px in lay:
            if w==key and km>0:
                x0=px+s['adv']/2+18; ww=(s['adv']+36)*km; hh=size*0.5
                poly(x,[(x0,y-hh*0.35+dy),(x0-ww,y-hh*0.5+dy),(x0-ww,y+hh*0.75+dy),(x0,y+hh*0.82+dy)],(1,0.84,0.32,1),0.9*a)
    for w,s,px in lay: blit(x,s,px,y+dy,1,a)
# ---------- persistent chrome ----------
def card_frame(x,t):
    k=eo(seg(t,0.2,1.4))*(1-eio(seg(t,OUTRO-0.3,OUTRO+0.3)))
    if k<=0: return
    # soft card body
    rrect(x,CX0,CY0+10,CX1-CX0,CY1-CY0,CR,(0.05,0.1,0.25,1),0.05*k)
    rrect(x,CX0,CY0,CX1-CX0,CY1-CY0,CR,(1,1,1,1),0.55*k)
    def half(sg):
        cx=540; m0=CY0; m1=CY1; xe=540+sg*(540-CX0)
        pts=[(cx,m0),(xe-sg*CR,m0)]
        pts+=arcp(xe-sg*CR,m0+CR,CR,-math.pi/2,-math.pi/2+sg*math.pi/2,12)
        pts+=[(xe,m1-CR)]
        pts+=arcp(xe-sg*CR,m1-CR,CR,0 if sg>0 else math.pi,math.pi/2,12)
        pts+=[(cx,m1)]
        return pts
    for sg,col in ((-1,LBLUE),(1,LGOLD)):
        pp=half(sg); poly(x,partial(pp,k),col,0.95,fill=False,lw=7,close=False)
        if k>0.5:
            P_=np.asarray(pp,float); d=np.r_[0,np.cumsum(np.hypot(*np.diff(P_,axis=0).T))]
            for j in range(4):
                u=((j+0.5)/4+0.02*t*sg)%1
                L_=u*d[-1]; i_=min(len(P_)-1,max(1,np.searchsorted(d,L_))); f_=(L_-d[i_-1])/max(d[i_]-d[i_-1],1e-6); q=P_[i_-1]+(P_[i_]-P_[i_-1])*f_
                circle(x,q[0],q[1],12 if j%2 else 9,col,k)
    kp=eo(seg(t,1.0,1.8))*(1-eio(seg(t,OUTRO-0.3,OUTRO+0.3)))
    for dx,dy,s_,cb in ((0,0,22,1),(30,-26,16,0),(34,8,14,1),(-26,-30,12,0),(58,-8,10,0)):
        if kp>0: rrect(x,CX0+70+dx-s_/2,CY1-70+dy-s_/2,s_*kp,s_*kp,2,LBLUE if cb else LGOLD,0.95)
def top_logo(x,t):
    k=back(seg(t,0.15,0.85)); ko=eio(seg(t,OUTRO-0.2,OUTRO+0.3))
    if k<=0 or ko>=1: return
    Rr=82; lg=logo_surface(124)
    x.save(); x.translate(540,CY0); s=S_(k*(1-ko)); x.scale(s,s)
    circle(x,0,7,Rr,(0,0,0),0.2); circle(x,0,0,Rr,RAWWHITE,1); circle(x,0,0,Rr,GOLD,1,fill=False,lw=5)
    x.set_source_surface(lg['s'],-lg['w']/2,-lg['h']/2+2); x.paint(); x.restore()
def bottom_handle(x,t):
    a=eo(seg(t,0.6,1.3))*(1-eio(seg(t,OUTRO-0.3,OUTRO+0.2)))
    if a<=0: return
    rrect(x,540-230,CY1-36,460,72,36,RAWWHITE,a); rrect(x,540-230,CY1-36,460,72,36,LGOLD,a,fill=False,lw=4)
    social_row(x,540,CY1,a,r=21,fs=32)
def progress(x,t,cur):
    # five dots at top of card; cur = active pair index (-1 none)
    a=eo(seg(t,BOUNDS[0]-0.3,BOUNDS[0]+0.2))*(1-eo(seg(t,BOUNDS[5],BOUNDS[5]+0.4)))
    if a<=0: return
    for i in range(5):
        cx=540+(2-i)*70; act=i==cur; done=i<cur
        r=22 if act else 16
        circle(x,cx,410,r,LGOLD if (act or done) else (0.8,0.84,0.92,1),a)
        if act: pop_ring(x,cx,410,34,seg(t,BOUNDS[i],BOUNDS[i]+0.5),a)
        blit(x,sprite('١٢٣٤٥'[i],26 if act else 20,NAVY if (act or done) else WT,b'Black'),cx,407,1,a)
# ---------- scenes ----------
def scene_hook(x,t):
    w5=T(3.8); w6=T(6.32)
    k=back(seg(t,OFF-0.2,OFF+0.4)); ko=eio(seg(t,w6-0.3,w6+0.2))
    if ko<1:
        lit=1-eio(seg(t,w5,w5+0.6)); fl=0.25*math.sin(t*40) if w5<t<w5+0.6 else 0
        bulb(x,540,700,1.05*k*(1-0.3*ko),cl(lit+fl),1-ko,t)
        text_line(x,["كلمة","واحدة","تقولها","كل","يوم…"],1090,T(0)-0.1,t,size=78,out=ko,key="واحدة",mark_t=T(0.8))
        text_line(x,["قد","تُطفئ","حماس","طلابك!"],1230,T(3.68)-0.1,t,size=92,out=ko,key="تُطفئ",keycol=(190,52,52),mark_t=T(3.8))
    if t>w6-0.3:
        kn=back(seg(t,w6-0.1,w6+0.4))
        x.save(); x.translate(540,760); x.scale(S_(kn),S_(kn))
        radial(x,0,0,330,GOLD,0.35); circle(x,0,0,170,LGOLD,1); circle(x,0,0,170,LBLUE,1,fill=False,lw=10)
        blit(x,sprite("٥",230,NAVY,b'Black'),0,-10,1,1); x.restore()
        pop_ring(x,540,760,200,seg(t,w6,w6+0.6),1)
        text_line(x,["عبارات…"],1100,T(6.68)-0.1,t,size=92)
        text_line(x,["بدّلها","من","الغد"],1230,T(7.72)-0.1,t,size=92,key="بدّلها",mark_t=T(7.8))
def scene_pair(i):
    p=PAIRS[i]; la,bad,bal,good,end=[T(v) for v in p['t']]
    def fn(x,t):
        progress(x,t,i)
        # --- "don't say" card ---
        kc=eo(seg(t,la-0.1,la+0.35)); dim=eio(seg(t,bal,bal+0.4))
        sc=lerp(1,0.9,dim); cy=lerp(690,640,dim)
        x.save(); x.translate(540,cy); x.scale(sc,sc)
        a=kc*lerp(1,0.6,dim)
        rrect(x,-400,-150,800,300,40,(0.99,0.92,0.91,1),a); rrect(x,-400,-150,800,300,40,(0.92,0.55,0.55,1),a,fill=False,lw=4)
        pw=230; rrect(x,400-pw-24,-178,pw,62,31,(0.75,0.2,0.2,1),a)
        blit(x,mi(0xe5cd,34,WT),400-24-40,-147,1,a); blit(x,sprite("لا تقل",34,WT,b'Black'),400-24-pw/2-22,-150,1,a)
        blit(x,mi(0xe811,70,RED),-310,10,1,a)
        kb=eo(seg(t,bad-0.1,bad+0.35)); sp=sprite(p['bad'],100,NAVY,b'Black')
        blit(x,sp,40,10+lerp(40,0,kb),1,a*kb)
        ks=eio(seg(t,bal-0.15,bal+0.3))
        if ks>0:
            x0=40+sp['adv']/2+20; x1=40-sp['adv']/2-20
            poly(x,[(x0,8),(lerp(x0,x1,ks),18)],(0.8,0.15,0.15,1),a/lerp(1,0.6,dim),fill=False,lw=12,close=False)
        x.restore()
        # --- "say" card ---
        kg=back(seg(t,bal-0.05,bal+0.4),1.3)
        if kg>0:
            cy=1080; x.save(); x.translate(540,cy+lerp(80,0,eo(seg(t,bal-0.05,bal+0.4)))); a=cl(kg*1.5)
            rrect(x,-395,-200,790,400,44,(0.91,0.95,1.0,1),a); rrect(x,-395,-200,790,400,44,LBLUE,a,fill=False,lw=5)
            pw=230; rrect(x,395-pw-24,-230,pw,62,31,LBLUE,a)
            blit(x,mi(0xe5ca,36,WT),395-24-40,-199,1,a); blit(x,sprite("بل قل",34,WT,b'Black'),395-24-pw/2-22,-202,1,a)
            blit(x,mi(0xe815,64,(46,150,90)),-330,-150,1,a*eo(seg(t,good,good+0.4)))
            x.restore()
            lines=p['good']; n=len(lines); size=86 if max(len(' '.join(l)) for l in lines)<16 else 76
            ys=[1080] if n==1 else [1030,1150]
            if n==2 and len(lines[0])==1 and len(lines[1])==1: ys=[1020,1150]
            # reveal lines on the words' timing
            wi=0; gw=[w for l in lines for w in l]
            # word start times for the good phrase come from the voice stamps
            for li,l in enumerate(lines):
                t0=good+ (0 if li==0 else (end-good)*0.45)
                text_line(x,l,ys[li],t0-0.1,t,size=size,key=p['key'] if p['key'] in l else None,mark_t=(end-0.9))
            if t>end-0.6: sparkles(x,540,1080,430,eo(seg(t,end-0.6,end))*(1-seg(t,end+0.4,end+1.2)),t,8)
    return fn
def scene_cta(x,t):
    s,sd,wr,q=[T(CTA[k]) for k in ('save','send','write','q')]
    kb=back(seg(t,s-0.1,s+0.4)); kd=back(seg(t,sd-0.1,sd+0.4))
    for cx,code,k,gold,lab in ((700,0xe866,kb,True,"احفظ"),(380,0xe163,kd,False,"أرسله لمعلّم")):
        if k<=0: continue
        x.save(); x.translate(cx,620); x.scale(S_(k),S_(k))
        circle(x,0,0,105,LGOLD if gold else LBLUE,1); blit(x,mi(code,110,NAVY if gold else WT),0,0,1,1); x.restore()
        pop_ring(x,cx,620,130,seg(t,(s if gold else sd),(s if gold else sd)+0.6),1)
        blit(x,sprite(lab,44,NAVY,b'Black'),cx,790,1,cl(k))
    kq=back(seg(t,wr-0.1,wr+0.45),1.3)
    if kq>0:
        x.save(); x.translate(540,1110); x.scale(S_(kq),S_(kq))
        rrect(x,-395,-150,790,300,50,LBLUE,1); poly(x,[(-260,140),(-300,220),(-190,140)],LBLUE,1)
        blit(x,mi(0xe0bf,56,(246,196,72)),330,-90,1,1)
        x.restore()
        text_line(x,["أي","عبارة"],1060,q-0.1,t,size=84,col=WT,key="عبارة",keycol=NAVY,mark_t=q+0.3)
        text_line(x,["ستبدأ","بها","غدًا؟"],1170,T(46.08)-0.1,t,size=84,col=WT)
    # "write in comments" label
    kw=eo(seg(t,wr,wr+0.4))
    if kw>0: blit(x,sprite("اكتبها في التعليقات 👇".replace(' 👇',''),40,BLUEC,b'Bold'),540,1350+lerp(20,0,kw),1,kw)
SCENES=[scene_hook]+[scene_pair(i) for i in range(5)]+[scene_cta]
def scene_at(t):
    si=0
    for i,b in enumerate(BOUNDS):
        if t>=b: si=i+1
    return si
def draw(x,t):
    fin=eio(seg(t,OUTRO-0.3,OUTRO+0.2))
    if fin>=1: return
    si=scene_at(t); b=BOUNDS[si-1] if si>0 else -9
    if si>0 and t<b+TR:
        e=eio((t-b)/TR)
        x.push_group(); SCENES[si-1](x,t); A=x.pop_group()
        x.push_group(); SCENES[si](x,t); B=x.pop_group()
        x.save(); x.translate(-W*0.35*e,0); x.set_source(A); x.paint_with_alpha((1-e)*(1-fin)); x.restore()
        x.save(); x.translate(W*(1-e),0); x.set_source(B); x.paint_with_alpha(1-fin); x.restore()
    else:
        x.push_group(); SCENES[si](x,t); A=x.pop_group(); x.set_source(A); x.paint_with_alpha(1-fin)
def init():
    rng=np.random.default_rng(11)
    G['pt']=np.c_[rng.uniform(0,W,70),rng.uniform(0,H,70),rng.uniform(1.5,4,70),rng.uniform(0,6.3,70),rng.uniform(10,35,70)]
    G['bgc']=(0.975,0.962,0.93); G['tex']=grain(G['bgc'],0.05,5)
def frame(fi):
    t=fi/FPS; R.FT[0]=t
    surf=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); x=cairo.Context(surf); x.set_antialias(cairo.ANTIALIAS_BEST)
    R.background(x,t); card_frame(x,t)
    x.save(); x.new_path(); x.rectangle(CX0+6,CY0+6,CX1-CX0-12,CY1-CY0-12); x.clip(); x.translate(540,CYC); x.scale(CSC,CSC); x.translate(-540,-890); draw(x,t); x.restore()
    top_logo(x,t); bottom_handle(x,t); R.outro(x,t)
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
