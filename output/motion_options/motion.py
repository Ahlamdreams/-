import sys,os,math,subprocess,numpy as np,cairo
sys.path.insert(0,'/tmp/claude-0/s/399098779134/scratchpad/v23code')
os.environ['STYLE']='minimal'
import render as R
from render import *
from multiprocessing import Pool
from PIL import Image, ImageFilter
WORDS=["جرّب","هذه","الأوامر","الأربعة"]; KEY=3
SEGT=4.0
def layout(size=76):
    sps=[sprite(w,size if j!=KEY else size+4,(37,84,169) if j==KEY else (255,255,255),b'Black') for j,w in enumerate(WORDS)]
    gap=28; tot=sum(s['adv'] for s in sps)+gap*(len(sps)-1); xr=540+tot/2; pos=[]
    for s in sps: pos.append(xr-s['adv']/2); xr-=s['adv']+gap
    return sps,pos
BL={}
def blurred(sp,r):
    k=(id(sp),r)
    if k not in BL:
        w,h=sp['w'],sp['h']; buf=np.ndarray((h,cairo.ImageSurface.format_stride_for_width(cairo.FORMAT_ARGB32,w)//4,4),np.uint8,sp['s'].get_data())[:, :w]
        im=Image.fromarray(buf[...,[2,1,0,3]].copy(),'RGBA').filter(ImageFilter.GaussianBlur(r))
        BL[k]=dict(s=to_surface(im),w=w,h=h,adv=sp['adv'])
    return BL[k]
Y=1250
def textA(x,t):   # soft fade + blur in, calm fade out
    sps,pos=layout()
    out=seg(t,3.2,3.7)
    for j,(sp,px) in enumerate(zip(sps,pos)):
        k=seg(t,0.3+j*0.28,0.9+j*0.28)
        if k<=0: continue
        b=int(round((1-eo(k))*8))
        s_=blurred(sp,b) if b>0 else sp
        blit(x,s_,px,Y+lerp(14,0,eo(k)),1,eo(k)*(1-out))
        if j==KEY and k>0.5: rrect(x,px-sp['adv']/2,Y+52,sp['adv']*eo(seg(t,1.6,2.1)),8,4,LGOLD,1-out)
def textB(x,t):   # pop per word with bounce, exit shrink
    sps,pos=layout()
    out=eio(seg(t,3.2,3.6))
    for j,(sp,px) in enumerate(zip(sps,pos)):
        k=seg(t,0.3+j*0.22,0.7+j*0.22)
        if k<=0: continue
        sc=back(k,2.2)*(1-0.4*out)
        if j==KEY:
            kp=back(seg(t,1.4,1.8),2.0)
            if kp>0:
                x.save(); x.translate(px,Y); x.scale(S_(kp),S_(kp)); rrect(x,-sp['adv']/2-22,-58,sp['adv']+44,110,55,LGOLD,1-out); x.restore()
            sp=sprite(WORDS[j],80,(14,32,80),b'Black')
        blit(x,sp,px,Y,sc,cl(k*3)*(1-out))
def textC(x,t):   # smooth right-to-left wipe reveal with caret, wipe-out
    sps,pos=layout()
    left=pos[-1]-sps[-1]['adv']/2-10; right=pos[0]+sps[0]['adv']/2+10
    r=eio(seg(t,0.3,1.9)); o=eio(seg(t,3.1,3.7))
    xr=lerp(right,left,r); xo=lerp(right,left,o)
    x.save(); x.new_path(); x.rectangle(xr,Y-90,xo-xr,180); x.clip()
    for sp,px in zip(sps,pos): blit(x,sp,px,Y,1,1)
    x.restore()
    if 0<r<1: rrect(x,xr-3,Y-55,6,110,3,LBLUE,1)
    kh=eo(seg(t,2.0,2.4))*(1-o)
    sp=sps[KEY]; px=pos[KEY]
    if kh>0: rrect(x,px+sp['adv']/2+10-(sp['adv']+20)*kh,Y-60,(sp['adv']+20)*kh,120,18,LGOLD,0.35)
def textD(x,t):   # whole line slides up as one block, marker sweeps behind key word, slides out down
    sps,pos=layout()
    k=eo(seg(t,0.3,0.9)); o=eio(seg(t,3.2,3.7))
    dy=lerp(60,0,k)+o*60; a=k*(1-o)
    sp=sps[KEY]; px=pos[KEY]; km=eio(seg(t,1.1,1.7))
    if km>0:
        x0=px+sp['adv']/2+16; w=(sp['adv']+32)*km
        poly(x,[(x0,Y-30+dy),(x0-w,Y-38+dy),(x0-w,Y+44+dy),(x0,Y+48+dy)],(1,0.85,0.3,1),0.85*a)
    for sp_,px_ in zip(sps,pos): blit(x,sp_,px_,Y+dy,1,a)
TEXTS=[(textA,"أ. ظهور ناعم بضباب"),(textB,"ب. قفزة مرحة"),(textC,"ج. مسح من اليمين"),(textD,"د. سطر كامل + قلم تظليل")]
def tag(x,txt,a):
    sp=sprite(txt,40,(255,255,254),b'Black'); w=sp['adv']+60
    rrect(x,540-w/2,300,w,72,36,LBLUE,a); blit(x,sp,540,333,1,a)
# --- transitions demo: scene A (Muse + chips) -> scene B (chat phone) ---
def sceneA(x):
    fluffy(x,540,700,170,1,1.0)
    for j,(lab,ic) in enumerate(CMDS[:2]): chip(x,lab,540+(1-2*j)*200,980,1,1,gold=(j==0),icon=ic,fs=34)
def sceneB(x,t):
    x.save(); x.translate(540,760); x.scale(0.7,0.7); wa_phone(x,1); wa_wall(x,1,t); wa_header(x,1,t,0); wa_input(x,1,t,None,0)
    x.save(); x.translate(-218,-280); wa_bubble(x,'in',0,0,400,96,1); s_=sprite("أهلًا! أنا Muse",28,WA_TXT,b'Black'); blit(x,s_,380-s_['adv']/2,46,1,1); x.restore()
    x.restore()
def grp(x,fn):
    x.push_group(); fn(); return x.pop_group()
def tr1(x,p,t):  # soft dissolve + gentle zoom
    e=eio(p); A=grp(x,lambda:(x.save(),x.translate(540,700),x.scale(1+0.06*e,1+0.06*e),x.translate(-540,-700),sceneA(x),x.restore()))
    B=grp(x,lambda:(x.save(),x.translate(540,700),x.scale(1.06-0.06*e,1.06-0.06*e),x.translate(-540,-700),sceneB(x,t),x.restore()))
    x.set_source(A); x.paint_with_alpha(1-e); x.set_source(B); x.paint_with_alpha(e)
def tr2(x,p,t):  # phone-like swipe (both move, with parallax + shadow)
    e=eio(p); A=grp(x,lambda:sceneA(x)); B=grp(x,lambda:sceneB(x,t))
    x.save(); x.translate(-W*0.35*e,0); x.set_source(A); x.paint_with_alpha(1-0.5*e); x.restore()
    x.save(); x.translate(W*(1-e),0); rrect(x,-30,0,30,H,0,(0,0,0),0.12*(1-abs(1-2*e))); x.set_source(B); x.paint(); x.restore()
def tr3(x,p,t):  # match-cut circle grows from Muse avatar and reveals next scene
    e=eio(p); A=grp(x,lambda:sceneA(x)); B=grp(x,lambda:sceneB(x,t))
    x.set_source(A); x.paint()
    r=lerp(170,1500,e)
    x.save(); x.new_path(); x.arc(540,700,r,0,2*math.pi); x.clip(); x.set_source(G['tex'] if False else B); x.paint(); x.restore()
    circle(x,540,700,r,LGOLD,(1-e),fill=False,lw=6)
def tr4(x,p,t):  # whip blur (fast slide with motion streaks)
    e=eio(p); A=grp(x,lambda:sceneA(x)); B=grp(x,lambda:sceneB(x,t))
    src=A if e<0.5 else B; off=(e*2 if e<0.5 else e*2-2)*W*0.6
    for j in range(6):
        x.save(); x.translate(off+j*18*math.sin(math.pi*e),0); x.set_source(src); x.paint_with_alpha(0.22 if j else 0.5); x.restore()
TRS=[(tr1,"١. تلاشٍ ناعم مع تقريب"),(tr2,"٢. سحب مثل الجوال"),(tr3,"٣. دائرة تنطلق من العنصر"),(tr4,"٤. مسحة سريعة")]
def frame(arg):
    mode,fi=arg; t=fi/30
    surf=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); x=cairo.Context(surf); x.set_antialias(cairo.ANTIALIAS_BEST)
    R.FT[0]=t; background(x,t+10)
    i=min(3,int(t//SEGT)); lt=t-i*SEGT
    if mode==0:
        fn,lab=TEXTS[i]; tag(x,lab,1); fluffy(x,540,760,150,1,t); fn(x,lt)
    else:
        fn,lab=TRS[i]; tag(x,lab,1)
        p=seg(lt,1.2,2.2) if lt<2.6 else 1-seg(lt,2.6,3.6)
        if p<=0: sceneA(x)
        elif p>=1: sceneB(x,t)
        else: fn(x,p,t)
    logo_frame(x,t+10); footer(x,t+10); corner_logo(x,t+10)
    surf.flush(); a=np.ndarray((H,W,4),np.uint8,surf.get_data()); return a[...,[2,1,0]].tobytes()
if __name__=='__main__':
    mode=int(sys.argv[1]); out=sys.argv[2]
    if len(sys.argv)>3:
        R.init()
        for tt in sys.argv[3].split(','): Image.frombytes('RGB',(W,H),frame((mode,int(float(tt)*30)))).save(f"{out}_{tt}.png")
        sys.exit()
    NFm=int(SEGT*4*30)
    p=subprocess.Popen(['ffmpeg','-y','-loglevel','error','-f','rawvideo','-pix_fmt','rgb24','-s',f'{W}x{H}','-r','30','-i','-','-c:v','libx264','-preset','medium','-crf','20','-pix_fmt','yuv420p',out],stdin=subprocess.PIPE)
    with Pool(4,initializer=R.init) as pool:
        for b in pool.imap(frame,[(mode,f) for f in range(NFm)],chunksize=4): p.stdin.write(b)
    p.stdin.close(); p.wait()
