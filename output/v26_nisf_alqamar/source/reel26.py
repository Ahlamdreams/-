# Reel v26: «نصف القمر» — end of first semester, illustrated night story
import sys,os,math,json,subprocess,numpy as np,cairo
HERE=os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0,HERE+'/../v24code')
import reel24 as B
from reel24 import (R,W,H,FPS,cl,seg,eo,eio,back,lerp,circle,rrect,poly,radial,sprite,blit,mi,pop_ring,LBLUE,LGOLD,GOLD,
                    RAWWHITE,S_,G,sparkles,NAVY,BLUEC,text_line,card_frame,top_logo,bottom_handle,init,arcp)
from PIL import Image
from multiprocessing import Pool
TM=json.load(open(HERE+'/../v26/times.json'))   # {'tempo':..,'lines':[[start,end,[word starts]],...]}
TEMPO=TM['tempo']; OFF=1.0; VOICE_LEN=TM['len']
def T(w): return OFF+w/TEMPO
LN=[[T(a),T(b),[T(w) for w in ws]] for a,b,ws in TM['lines']]
def ls(i): return LN[i][0]
def le(i): return LN[i][1]
def lw(i,j): return LN[i][2][j]
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.6; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=740
IV=(255,255,254); GL=(247,198,80); SOFTW=(214,222,245)
B.CY0=190; B.CY1=1700
CX0,CY0,CX1,CY1,CR=B.CX0,B.CY0,B.CX1,B.CY1,B.CR
CXC=600
# scene starts: 0 theme, 1 bag, 2 lamp, 3 rise together, 4 midway, 5 final window (lines 5 & 6)
SC=[0]+[ls(i)-0.25 for i in (1,2,3,4,5)]
PH=[0.12,0.25,0.38,0.5]          # side-moon illumination per memory scene
def F(c,a=1): return (c[0]/255,c[1]/255,c[2]/255,a) if max(c)>1 else (c[0],c[1],c[2],a)
# ---------------- drawing helpers ----------------
def rr_path(x,x0,y0,w,h,r):
    x.new_path(); x.arc(x0+w-r,y0+r,r,-math.pi/2,0); x.arc(x0+w-r,y0+h-r,r,0,math.pi/2); x.arc(x0+r,y0+h-r,r,math.pi/2,math.pi); x.arc(x0+r,y0+r,r,math.pi,1.5*math.pi); x.close_path()
STARS=None
def sky(x,t,warm=0.0):
    global STARS
    if STARS is None:
        rng=np.random.default_rng(7); STARS=np.c_[rng.uniform(0,W,110),rng.uniform(0,H-400,110),rng.uniform(1.2,3.6,110),rng.uniform(0,6.28,110)]
    x.save()
    g=cairo.LinearGradient(0,0,0,H)
    g.add_color_stop_rgb(0,lerp(0.04,0.10,warm),lerp(0.07,0.12,warm),lerp(0.20,0.30,warm))
    g.add_color_stop_rgb(0.65,lerp(0.09,0.30,warm),lerp(0.13,0.22,warm),lerp(0.32,0.42,warm))
    g.add_color_stop_rgb(1,lerp(0.16,0.62,warm),lerp(0.18,0.40,warm),lerp(0.40,0.45,warm))
    x.set_source(g); x.paint()
    for sx,sy,s,p in STARS:
        tw=0.45+0.55*abs(math.sin(t*1.3+p)); circle(x,sx,sy,s,(1,0.96,0.85,1),tw*0.9)
    # soft clouds
    for i,(cx,cy,sc) in enumerate(((250,1560,1.3),(850,1640,1.1),(540,1800,1.7))):
        cx+=18*math.sin(t*0.2+i)
        for dx,dy,r in ((-90,10,70),(-20,-25,90),(70,5,75),(140,20,55)):
            circle(x,cx+dx*sc,cy+dy*sc,r*sc,(0.75,0.78,0.95,1),0.07)
    x.restore()
def moon(x,cx,cy,r,f,a,glow=1.0,dotted_rest=False,t=0):
    """f = lit fraction of the diameter, lit from the right."""
    if a<=0 or r<=1: return
    if glow>0: radial(x,cx,cy,r*2.6,GOLD,0.35*a*glow)
    circle(x,cx,cy,r,(0.16,0.2,0.36,1),a)
    x.save(); x.new_path(); x.arc(cx,cy,r,0,2*math.pi); x.clip()
    g=cairo.RadialGradient(cx+r*0.3,cy-r*0.3,r*0.1,cx,cy,r*1.1); g.add_color_stop_rgb(0,1,0.95,0.75); g.add_color_stop_rgb(1,0.96,0.78,0.35)
    x.new_path(); x.arc(cx,cy,r,-math.pi/2,math.pi/2); x.close_path(); x.set_source(g); x.fill_preserve() if False else x.fill()
    rx=abs(1-2*f)*r
    x.save(); x.translate(cx,cy); x.scale(max(rx,0.01),r); x.new_path(); x.arc(0,0,1,0,2*math.pi); x.restore()
    if f<0.5: x.set_source_rgb(0.16,0.2,0.36); x.fill()
    else: x.set_source(g); x.fill()
    # craters
    for dx,dy,cr in ((0.45,-0.2,0.12),(0.6,0.35,0.08),(0.25,0.5,0.06)):
        if dx>1-2*f-0.05 or f>=0.5: circle(x,cx+dx*r,cy+dy*r,cr*r,(0.9,0.68,0.3,1),0.35)
    x.restore()
    x.save(); x.new_path(); x.arc(cx,cy,r,0,2*math.pi); x.set_line_width(3); x.set_source_rgba(1,0.9,0.6,0.5*a); x.stroke(); x.restore()
    if dotted_rest:
        n=26
        for i in range(n):
            ang=math.pi/2+math.pi*i/(n-1)+0.02*math.sin(t*2)
            circle(x,cx+r*math.cos(ang),cy+r*math.sin(ang),5,(1,0.86,0.4,1),a*(0.5+0.5*abs(math.sin(t*2+i*0.5))))
def side_moons(x,t):
    a=eo(seg(t,SC[1]-0.4,SC[1]+0.2))*(1-eio(seg(t,SC[5]+0.1,SC[5]+0.6)))
    if a<=0: return
    x0=112; ys=[560,800,1040,1280]
    poly(x,[(x0,ys[0]),(x0,ys[-1])],(0.85,0.75,0.45,1),0.35*a,fill=False,lw=3,close=False)
    for i,y in enumerate(ys):
        on=t>=SC[i+1]; k=seg(t,SC[i+1],SC[i+1]+0.6)
        moon(x,x0,y,lerp(26,34,eo(k)) if on else 24,PH[i],a*(1 if on else 0.45),glow=0.8*eo(k) if on else 0)
        if on: pop_ring(x,x0,y,50,k,a)
def bag(x,cx,cy,s,a,t):
    x.save(); x.translate(cx,cy); x.scale(s,s)
    rrect(x,-70,-150,140,60,30,(0.55,0.35,0.2,1),a,fill=False,lw=16)
    rrect(x,-150,-110,300,330,60,(0.2,0.42,0.8,1),a); rrect(x,-150,-110,300,150,60,(0.25,0.5,0.9,1),a)
    rrect(x,-110,70,220,120,30,(0.17,0.36,0.7,1),a); rrect(x,-30,-10,60,40,10,LGOLD,a)
    poly(x,[(-150,-30),(150,-30)],(0.12,0.28,0.6,1),a,fill=False,lw=5,close=False)
    x.restore()
def lamp(x,cx,cy,s,a,on,t):
    x.save(); x.translate(cx,cy); x.scale(s,s)
    if on>0:
        x.save(); x.new_path(); x.move_to(-40,-90); x.line_to(40,-90); x.line_to(250,170); x.line_to(-250,170); x.close_path()
        g=cairo.LinearGradient(0,-90,0,170); g.add_color_stop_rgba(0,1,0.88,0.5,0.55*on*a); g.add_color_stop_rgba(1,1,0.88,0.5,0.0); x.set_source(g); x.fill(); x.restore()
    poly(x,[(-60,-90),(60,-90),(30,-170),(-30,-170)],LGOLD,a); poly(x,[(0,-170),(0,-260),(-150,-330)],(0.85,0.85,0.92,1),a,fill=False,lw=12,close=False)
    rrect(x,-180,-345,70,30,15,(0.85,0.85,0.92,1),a)
    x.restore()
def notebook(x,cx,cy,s,a,prog=1.0):
    x.save(); x.translate(cx,cy); x.scale(s,s)
    poly(x,[(-230,-70),(0,-50),(230,-70),(230,90),(0,110),(-230,90)],(0.97,0.95,0.9,1),a)
    poly(x,[(0,-50),(0,110)],(0.75,0.72,0.65,1),a,fill=False,lw=4,close=False)
    for j in range(4):
        L=lerp(0,170,cl(prog*4-j)); y=-30+j*30
        if L>0: poly(x,[(200,y-4),(200-L,y)],(0.3,0.36,0.55,1),a,fill=False,lw=5,close=False)
        L2=lerp(0,170,cl(prog*4-j-0.5))
        if L2>0: poly(x,[(-30,y),(-30-L2,y-4)],(0.3,0.36,0.55,1),a,fill=False,lw=5,close=False)
    x.restore()
def figure(x,cx,cy,s,a,col,lean=0.0):
    x.save(); x.translate(cx,cy); x.rotate(lean); x.scale(s,s)
    circle(x,0,-140,38,col,a); x.new_path(); x.move_to(-60,40); x.curve_to(-60,-90,60,-90,60,40); x.close_path(); x.set_source_rgba(*col[:3],a); x.fill()
    x.restore()
def plane(x,cx,cy,s,rot,a):
    x.save(); x.translate(cx,cy); x.rotate(rot); x.scale(s,s)
    poly(x,[(80,0),(-60,-40),(-30,0)],(0.98,0.97,0.93,1),a); poly(x,[(80,0),(-30,0),(-60,40)],(0.85,0.84,0.8,1),a)
    poly(x,[(80,0),(-60,-40),(-30,0),(-60,40)],(0.95,0.78,0.3,1),a,fill=False,lw=3)
    x.restore()
def window(x,cx,cy,w,h,a,open_k=0.0):
    x0=cx-w/2; y0=cy-h/2
    # arch top
    x.save(); x.new_path(); x.move_to(x0,y0+w/2); x.arc(cx,y0+w/2,w/2,math.pi,2*math.pi); x.line_to(x0+w,y0+h); x.line_to(x0,y0+h); x.close_path()
    x.set_line_width(22); x.set_source_rgba(0.55,0.38,0.24,a); x.stroke_preserve(); x.set_line_width(8); x.set_source_rgba(0.85,0.65,0.35,a); x.stroke(); x.restore()
    poly(x,[(cx,y0+20),(cx,y0+h)],(0.55,0.38,0.24,1),a,fill=False,lw=10,close=False)
    poly(x,[(x0,y0+h*0.6),(x0+w,y0+h*0.6)],(0.55,0.38,0.24,1),a,fill=False,lw=10,close=False)
    rrect(x,x0-50,y0+h,w+100,34,10,(0.55,0.38,0.24,1),a)
def curtain(x,t,a):
    # left curtain swaying gently (the "something on the side")
    sw=14*math.sin(t*0.9)
    x.save(); x.new_path(); x.move_to(CX0+10,CY0+60)
    x.curve_to(CX0+150+sw,CY0+400,CX0+90-sw,CY0+900,CX0+190+sw,H); x.line_to(0,H); x.line_to(0,CY0+60); x.close_path()
    g=cairo.LinearGradient(CX0,0,CX0+180,0); g.add_color_stop_rgba(0,0.55,0.18,0.25,0.95*a); g.add_color_stop_rgba(1,0.75,0.3,0.35,0.85*a); x.set_source(g); x.fill(); x.restore()
    for k in range(3): poly(x,[(CX0+40+k*35,CY0+90),(CX0+40+k*35+sw*0.6,CY1-140)],(0.45,0.12,0.18,1),0.35*a,fill=False,lw=4,close=False)
    rrect(x,-10,CY0+40,W+20,24,12,(0.85,0.65,0.35,1),a)
BGS={1:((0.03,0.42,0.46),(0.05,0.62,0.6)),2:((0.22,0.10,0.42),(0.42,0.18,0.55)),3:((0.86,0.36,0.34),(0.98,0.58,0.42)),4:((0.10,0.32,0.78),(0.30,0.62,0.98))}
def colorbg(x,i,t):
    c0,c1=BGS[i]; g=cairo.LinearGradient(0,0,W*0.4,H); g.add_color_stop_rgb(0,*c0); g.add_color_stop_rgb(1,*c1); x.set_source(g); x.paint()
    rng=np.random.default_rng(10+i)
    for j in range(7):   # big soft discs
        cx=rng.uniform(0,W); cy=rng.uniform(0,H); r=rng.uniform(160,420)
        circle(x,cx+30*math.sin(t*0.3+j),cy+30*math.cos(t*0.25+j),r,(1,1,1,1),0.05)
    for j in range(36):  # tiny sparkles / dots pattern
        px=rng.uniform(0,W); py=(rng.uniform(0,H)-20*t*rng.uniform(0.3,1))%H
        circle(x,px,py,rng.uniform(2,5),(1,0.92,0.7,1),0.35+0.3*math.sin(t*2+j))
    # bold diagonal accent band
    x.save(); x.translate(W*0.85,H*0.12); x.rotate(-0.5); rrect(x,-600,-28,1200,56,28,(1,1,1,1),0.07); rrect(x,-600,60,1200,18,9,(1,0.85,0.4,1),0.18); x.restore()
# ---------------- text ----------------
def tl(x,words,y,t0,t,**k): text_line(x,words,y,t0-0.08,t,cx=CXC if k.pop('side',True) else 540,**k)
# ---------------- scenes ----------------
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=eo(seg(t,0.4,1.6)); f=lerp(0.06,0.5,eio(seg(t,lw(0,2),le(0))))
    moon(x,CXC,700,190*k,f,1,t=t)
    sparkles(x,CXC,700,260,0.6*k,t,8)
    tl(x,["انتهى","الفصل","الأول…"],1120,ls(0),t,size=88,col=IV,key="الأول…",keycol=GL,mark_t=None,side=False)
    tl(x,["واكتمل","نصف","القمر"],1250,lw(0,3),t,size=96,col=GL,side=False)
def s1(x,t):
    colorbg(x,1,t)
    t0=ls(1); kb=back(seg(t,t0-0.1,t0+0.5))
    radial(x,CXC,760,330,GOLD,0.25*kb)
    bag(x,CXC,780,0.95*S_(kb),1,t)
    for j in range(4):
        kf=seg(t,t0+0.5+j*0.35,t0+0.8+j*0.35)
        if kf>0:
            fx=CXC-240+j*160; fy=1010+(j%2)*30
            x.save(); x.translate(fx,fy); x.rotate(-0.25); rrect(x,-16,-26,32,52,16,(1,0.9,0.6,1),0.75*kf); x.restore()
    kh=seg(t,lw(1,3)-0.2,lw(1,3)+0.4)
    if kh>0:
        for j in range(6):
            ang=-math.pi/2+(j-2.5)*0.4; r=lerp(140,260,eo(kh))
            circle(x,CXC+r*math.cos(ang),700+r*math.sin(ang),8,(1,0.86,0.4,1),kh*(1-seg(t,lw(1,3)+1.2,lw(1,3)+2)))
    tl(x,["بدأنا","بخطوة","صغيرة…"],1160,t0,t,size=84,col=IV,key="صغيرة…",keycol=GL)
    tl(x,["وحقيبة","مليئة","بالأمل"],1290,lw(1,3),t,size=84,col=IV,key="بالأمل",keycol=GL,mark_t=None)
def s2(x,t):
    colorbg(x,2,t)
    t0=ls(2); k=eo(seg(t,t0-0.1,t0+0.5)); on=eo(seg(t,t0+0.2,t0+0.6))*(0.85+0.15*math.sin(t*9)**2)
    lamp(x,CXC+40,820,1.0,k,on,t)
    notebook(x,CXC,1010,0.95,k,seg(t,t0+0.5,le(2)))
    tl(x,["سهرنا…"],1240,t0,t,size=96,col=IV)
    tl(x,["وتعلّمنا"],1360,lw(2,1),t,size=96,col=GL)
def s3(x,t):
    colorbg(x,3,t)
    t0=ls(3); w1=lw(3,2)
    k=eo(seg(t,t0-0.1,t0+0.4))
    rise=eio(seg(t,w1-0.2,w1+0.9))
    figure(x,CXC+120,lerp(990,960,rise),1.0,k,(1,0.95,0.85,1),lean=lerp(0.55,0,rise))
    figure(x,CXC-120,900,1.0,k,(0.55,0.7,1.0,1))
    # helping hand line
    if rise>0: poly(x,[(CXC-60,840),(lerp(CXC-60,CXC+60,eo(seg(t,w1-0.5,w1))),lerp(840,860,rise))],(0.55,0.7,1.0,1),k,fill=False,lw=18,close=False)
    kh=back(seg(t,w1+0.6,w1+1.1))
    if kh>0:
        x.save(); x.translate(CXC,700); x.scale(S_(kh),S_(kh)); blit(x,mi(0xe87d,90,(240,110,120)),0,0,1,1); x.restore(); pop_ring(x,CXC,700,90,seg(t,w1+0.8,w1+1.4),1)
    tl(x,["تعثّرنا","أحيانًا…"],1170,t0,t,size=86,col=IV)
    tl(x,["ونهضنا","معًا"],1300,w1,t,size=96,col=IV,key="معًا",keycol=(14,32,80))
def s4(x,t):
    colorbg(x,4,t)
    t0=ls(4); k=eo(seg(t,t0-0.1,t0+0.4))
    # path from left to right with midpoint flag
    pts=[(CXC-330,1060),(CXC-160,960),(CXC,1000),(CXC+170,930),(CXC+340,860)]
    for i in range(40):
        u=i/39; seg_i=min(3,int(u*4)); f=u*4-seg_i; p0,p1=pts[seg_i],pts[seg_i+1]
        px=lerp(p0[0],p1[0],f); py=lerp(p0[1],p1[1],f)
        circle(x,px,py,6,(1,0.88,0.55,1),k*(1 if u<=0.5 else 0.4))
    kf=back(seg(t,lw(4,3)-0.2,lw(4,3)+0.3))
    if kf>0:
        poly(x,[(CXC,1000),(CXC,1000-150*kf)],(0.9,0.9,0.95,1),1,fill=False,lw=8,close=False)
        poly(x,[(CXC,1000-150*kf),(CXC+90*kf,1000-120*kf),(CXC,1000-90*kf)],LGOLD,1)
    pf=eio(seg(t,t0+0.2,lw(4,3)+0.2)); idx=pf*2  # plane travels to the midpoint
    si=min(1,int(idx)); f=idx-si; p0,p1=pts[si],pts[si+1]
    px=lerp(p0[0],p1[0],f); py=lerp(p0[1],p1[1],f)-120-20*math.sin(t*3)
    plane(x,px,py,1.1,-0.25,k)
    tl(x,["وها","نحن","اليوم…"],1210,t0,t,size=84,col=IV)
    tl(x,["في","منتصف","الطريق"],1340,lw(4,3),t,size=92,col=GL,key="منتصف",keycol=IV)
def s5(x,t):
    sky(x,t,warm=0.35*eio(seg(t,ls(5),ls(6)+2)))
    t0=ls(5); k=eo(seg(t,t0-0.2,t0+0.6))
    curtain(x,t,k)
    window(x,CXC,760,520,640,k)
    moon(x,CXC,700,150,0.5,k,dotted_rest=t>lw(5,3)-0.2,t=t)
    out=eio(seg(t,ls(6)-0.35,ls(6)-0.05))
    tl(x,["أما","النصف","الآخر…"],1200,t0,t,size=84,col=IV,out=out)
    tl(x,["فيكتمل","بإصرارك"],1330,lw(5,3),t,size=96,col=GL,key="بإصرارك",keycol=IV,out=out)
    if t>ls(6)-0.1:
        tl(x,["إجازة","سعيدة"],1180,ls(6),t,size=104,col=GL)
        kq=back(seg(t,lw(6,2)-0.1,lw(6,2)+0.4),1.3)
        if kq>0:
            x.save(); x.translate(CXC,1360); x.scale(S_(kq),S_(kq))
            rrect(x,-330,-70,660,140,40,(1,1,1,1),0.95); poly(x,[(-180,66),(-215,120),(-120,66)],(1,1,1,1),0.95)
            x.restore()
            tl(x,["ما","الذي","تفخر","به؟"],1340,lw(6,4),t,size=60,col=NAVY,key="تفخر",keycol=BLUEC)
        if t>le(6)-0.5: sparkles(x,CXC,700,240,eo(seg(t,le(6)-0.5,le(6)+0.3)),t,10)
SCENES=[s0,s1,s2,s3,s4,s5]
TR=0.75
def draw(x,t):
    si=sum(1 for b in SC[1:] if t>=b); b=SC[si] if si>0 else -9
    if not(si>0 and t<b+TR):
        SCENES[si](x,t); return
    e=(t-b)/TR; E=eio(e)
    x.push_group(); SCENES[si-1](x,t); A=x.pop_group(); x.push_group(); SCENES[si](x,t); Bp=x.pop_group()
    if si==1:      # light bursts out of the moon
        cx,cy=CXC,700; Rr=lerp(0,2300,E)
        x.set_source(A); x.paint()
        x.save(); x.new_path(); x.arc(cx,cy,max(Rr,0.1),0,2*math.pi); x.clip(); x.set_source(Bp); x.paint(); x.restore()
        circle(x,cx,cy,Rr,(1,0.85,0.45,1),1-E,fill=False,lw=24)
    elif si==2:    # bold diagonal wipe with a gold blade
        x.set_source(A); x.paint(); d=lerp(-700,W+H,E)
        x.save(); x.new_path(); x.move_to(d,0); x.line_to(d-H*0.6,H); x.line_to(-H,H); x.line_to(-H,0); x.close_path(); x.clip(); x.set_source(Bp); x.paint(); x.restore()
        poly(x,[(d,0),(d+70,0),(d+70-H*0.6,H),(d-H*0.6,H)],(1,0.82,0.3,1),1)
    elif si==3:    # vertical push
        x.save(); x.translate(0,-H*E); x.set_source(A); x.paint(); x.restore()
        x.save(); x.translate(0,H*(1-E)); x.set_source(Bp); x.paint(); x.restore()
        rrect(x,0,H*(1-E)-14,W,28,0,(1,0.85,0.4,1),1 if 0<E<1 else 0)
    elif si==4:    # zoom through
        x.save(); x.translate(540,960); s=lerp(1,2.4,E); x.scale(s,s); x.translate(-540,-960); x.set_source(A); x.paint(); x.restore()
        x.save(); x.translate(540,960); s=lerp(1.35,1,eo(e)); x.scale(s,s); x.translate(-540,-960); x.set_source(Bp); x.paint_with_alpha(eo(e)); x.restore()
    else:          # window doors open onto the night
        x.set_source(Bp); x.paint()
        for sg in (-1,1):
            x.save(); x.new_path(); x.rectangle(0 if sg<0 else W/2,0,W/2,H); x.clip(); x.translate(sg*W/2*E,0); x.set_source(A); x.paint(); x.restore()
        poly(x,[(W/2-W/2*E,0),(W/2-W/2*E,H)],(1,0.85,0.4,1),1-E,fill=False,lw=16,close=False); poly(x,[(W/2+W/2*E,0),(W/2+W/2*E,H)],(1,0.85,0.4,1),1-E,fill=False,lw=16,close=False)
def frame(fi):
    t=fi/FPS; R.FT[0]=t
    surf=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); x=cairo.Context(surf); x.set_antialias(cairo.ANTIALIAS_BEST)
    fin=eio(seg(t,OUTRO-0.4,OUTRO+0.2))
    if fin<1:
        x.push_group(); draw(x,t); side_moons(x,t); x.pop_group_to_source(); x.paint()
    if fin>0:
        x.push_group(); R.background(x,t); x.pop_group_to_source(); x.paint_with_alpha(fin)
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
