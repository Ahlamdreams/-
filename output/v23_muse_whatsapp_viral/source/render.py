import re
import cairo, numpy as np, math, sys, os, subprocess
from PIL import Image, ImageDraw, ImageFont, ImageFilter
from multiprocessing import Pool
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
import timeline as TL
ROOT=os.path.dirname(os.path.abspath(__file__))+'/..'
W,H,FPS=1080,1920,30
OFF=TL.OFF; VEND=OFF+TL.VOICE_LEN; OUTRO=VEND+3.6; DUR=OUTRO+4.6; NF=int(DUR*FPS)
P=None
NAVY1=(0.035,0.075,0.19); NAVY2=(0.075,0.16,0.36); CARD=(0.11,0.21,0.44)
GOLD=(0.96,0.75,0.24); GOLD2=(1.0,0.85,0.45); WHITE=(1,1,1); SOFT=(0.62,0.70,0.86)
HANDLE="@ahlamtrainer"
STYLE=os.environ.get('STYLE','minimal')
LIGHT=STYLE in ('minimal','paper')
LBLUE=(0.145,0.33,0.66); LGOLD=(0.95,0.78,0.30)
FG=(0.08,0.18,0.42); FG255=(20,46,107)
RAWWHITE=(1.0,1.0,0.99991)
FT=[0.0]
def cmap(c):
    if len(c)==4: return c[:3]
    if not LIGHT or c==RAWWHITE: return c
    r,g,b=c[:3]; mx,mn=max(c[:3]),min(c[:3]); lum=0.3*r+0.59*g+0.11*b
    if lum>0.78 and mx-mn<0.25: return FG
    if c==(0,0,0): return c
    if abs(r-0.11)<0.03 and abs(g-0.21)<0.03 and abs(b-0.44)<0.03: return (0.88,0.91,0.98)
    if lum<0.2: return (0.92,0.93,0.97)
    return c
GOLD=(0.95,0.75,0.24) if STYLE=='cinema' else (0.95,0.76,0.26)
VC=(540,650)   # visual centre
# ---------------- easing ----------------
def cl(x): return 0.0 if x<0 else 1.0 if x>1 else x
def seg(t,a,b): return cl((t-a)/(b-a)) if b>a else float(t>=a)
def eo(x): x=cl(x); return 1-(1-x)**3
def eio(x): x=cl(x); return x*x*(3-2*x)
def back(x,c=1.7):
    x=cl(x); return 1+(c+1)*(x-1)**3+c*(x-1)**2
def elastic(x):
    x=cl(x)
    if x in (0,1): return x
    return 2**(-10*x)*math.sin((x*10-0.75)*2*math.pi/3)+1
def lerp(a,b,k): return a+(b-a)*k
def mix(c1,c2,k): return tuple(lerp(a,b,k) for a,b in zip(c1,c2))
# ---------------- drawing helpers ----------------
def rgba(c,a,x):
    c=cmap(c); x.set_source_rgba(c[0],c[1],c[2],a)

def ink(x,a):
    if STYLE=='paper' and a>0.86:
        x.set_line_width(4); x.set_line_join(cairo.LINE_JOIN_ROUND); x.set_source_rgba(0.1,0.13,0.25,0.9*a); x.stroke_preserve()
def circle(x,cx,cy,r,c,a=1,fill=True,lw=4):
    if r<=0 or a<=0: return
    x.new_path(); x.arc(cx,cy,r,0,2*math.pi); rgba(c,a,x)
    if fill and r>9 and c!=RAWWHITE: x.fill_preserve(); ink(x,a); x.new_path()
    elif fill: x.fill()
    else: x.set_line_width(lw); x.stroke()
def rrect(x,x0,y0,w,h,r,c,a=1,fill=True,lw=4):
    if a<=0 or w<=0 or h<=0: return
    r=min(r,w/2,h/2); x.new_path()
    x.arc(x0+w-r,y0+r,r,-math.pi/2,0); x.arc(x0+w-r,y0+h-r,r,0,math.pi/2); x.arc(x0+r,y0+h-r,r,math.pi/2,math.pi); x.arc(x0+r,y0+r,r,math.pi,1.5*math.pi); x.close_path()
    rgba(c,a,x)
    if fill and w>14 and h>14 and c!=RAWWHITE: x.fill_preserve(); ink(x,a); x.new_path()
    elif fill: x.fill()
    else: x.set_line_width(lw); x.stroke()
def poly(x,pts,c,a=1,fill=True,lw=4,close=True):
    if a<=0 or len(pts)<2: return
    if STYLE=='paper':
        fr=int(FT[0]*8); amp=3.6 if not fill else 1.6
        pts=[(px+amp*math.sin(fr*1.7+i*2.3+px*0.013),py+amp*math.cos(fr*2.1+i*1.9+py*0.011)) for i,(px,py) in enumerate(pts)]
    x.new_path(); x.move_to(*pts[0])
    for p in pts[1:]: x.line_to(*p)
    if close: x.close_path()
    rgba(c,a,x)
    if fill and len(pts)<=12: x.fill_preserve(); ink(x,a); x.new_path()
    elif fill: x.fill()
    else: x.set_line_width(lw); x.set_line_join(cairo.LINE_JOIN_ROUND); x.set_line_cap(cairo.LINE_CAP_ROUND); x.stroke()
def partial(pts,k):
    """first fraction k (by length) of polyline"""
    if k<=0: return pts[:1]
    pts=np.asarray(pts,float); d=np.r_[0,np.cumsum(np.hypot(*np.diff(pts,axis=0).T))]; L=d[-1]*cl(k)
    i=np.searchsorted(d,L); 
    if i>=len(pts): return pts.tolist()
    f=(L-d[i-1])/max(d[i]-d[i-1],1e-6); return pts[:i].tolist()+[list(pts[i-1]+(pts[i]-pts[i-1])*f)]
def glowline(x,pts,c,a,lw,k=1.0,close=False):
    pp=partial(pts,k) if k<1 else pts
    if STYLE=='minimal': lw=lw*1.25
    for wmul,am in ((4.2,0.07),(2.4,0.14),(1,1)):
        poly(x,pp,c,a*am,fill=False,lw=lw*wmul,close=close and k>=1)
    if STYLE=='minimal' and 0<k<1 and len(pp)>1:
        circle(x,pp[-1][0],pp[-1][1],lw*1.7,c,a); circle(x,pp[-1][0],pp[-1][1],lw*3.2,c,0.25*a)
def arcp(cx,cy,r,a0,a1,n=64): return [(cx+r*math.cos(a0+(a1-a0)*i/n),cy+r*math.sin(a0+(a1-a0)*i/n)) for i in range(n+1)]
def radial(x,cx,cy,r,c,a):
    g=cairo.RadialGradient(cx,cy,0,cx,cy,r); g.add_color_stop_rgba(0,c[0],c[1],c[2],a); g.add_color_stop_rgba(1,c[0],c[1],c[2],0)
    x.set_source(g); x.new_path(); x.arc(cx,cy,r,0,2*math.pi); x.fill()
def star_pts(cx,cy,r,ri=None,n=5,rot=-math.pi/2):
    ri=ri or r*0.45; return [(cx+(r if i%2==0 else ri)*math.cos(rot+i*math.pi/n),cy+(r if i%2==0 else ri)*math.sin(rot+i*math.pi/n)) for i in range(2*n)]
def shape_pts(kind,r,n=96):
    out=[]
    for i in range(n):
        u=i/n; a=-math.pi/2+u*2*math.pi
        if kind=='circle': out.append((r*math.cos(a),r*math.sin(a)))
        else:
            verts={'square':[(r,-r),(r,r),(-r,r),(-r,-r)],'triangle':[(0,-r*1.15),(r*1.05,r*0.75),(-r*1.05,r*0.75)],
                   'arrow':[(0,-r*1.3),(r*0.95,-r*0.15),(r*0.38,-r*0.15),(r*0.38,r*1.1),(-r*0.38,r*1.1),(-r*0.38,-r*0.15),(-r*0.95,-r*0.15)]}[kind]
            if kind=='square': verts=[(0,-r)]+[(r,-r),(r,r),(-r,r),(-r,-r)]+[(0,-r)]; verts=verts[:-1]
            vv=verts+[verts[0]]; seglen=[math.dist(vv[j],vv[j+1]) for j in range(len(verts))]; L=sum(seglen); s=u*L
            for j,sl in enumerate(seglen):
                if s<=sl: f=s/sl; out.append((vv[j][0]+(vv[j+1][0]-vv[j][0])*f,vv[j][1]+(vv[j+1][1]-vv[j][1])*f)); break
                s-=sl
            else: out.append(vv[0])
    return np.array(out)
def person(x,cx,cy,s,c,a=1):
    circle(x,cx,cy-62*s,22*s,c,a)
    x.new_path(); x.move_to(cx-38*s,cy+20*s); x.curve_to(cx-38*s,cy-38*s,cx+38*s,cy-38*s,cx+38*s,cy+20*s); x.close_path(); rgba(c,a,x); x.fill()
def lock(x,cx,cy,s,a,open_k=0):
    rrect(x,cx-34*s,cy-22*s,68*s,56*s,10*s,GOLD,a)
    x.new_path(); x.arc(cx,cy-22*s-open_k*26*s,22*s,math.pi,2*math.pi); x.set_line_width(9*s); rgba(WHITE,a,x); x.stroke()
    x.new_path(); x.move_to(cx-22*s,cy-22*s-open_k*26*s); x.line_to(cx-22*s,cy-18*s-open_k*26*s); x.stroke()
    x.new_path(); x.move_to(cx+22*s,cy-22*s-open_k*26*s); x.line_to(cx+22*s,cy-14*s); x.stroke()
    circle(x,cx,cy+4*s,7*s,NAVY1,a)
def key(x,cx,cy,s,rot,a):
    x.save(); x.translate(cx,cy); x.rotate(rot); x.scale(s,s)
    circle(x,-50,0,26,GOLD,a,fill=False,lw=12); rrect(x,-26,-7,110,14,6,GOLD,a); rrect(x,60,0,12,26,3,GOLD,a); rrect(x,80,0,12,20,3,GOLD,a)
    x.restore()
def gear(x,cx,cy,r,rot,c,a,teeth=10):
    pts=[]
    for i in range(teeth*4):
        ang=rot+i*2*math.pi/(teeth*4); rr=r if (i%4) in (0,1) else r*0.78; pts.append((cx+rr*math.cos(ang),cy+rr*math.sin(ang)))
    poly(x,pts,c,a); circle(x,cx,cy,r*0.32,NAVY1,a)
def heart(x,cx,cy,s,c,a):
    x.new_path(); x.move_to(cx,cy+40*s)
    x.curve_to(cx-70*s,cy-5*s,cx-40*s,cy-60*s,cx,cy-25*s); x.curve_to(cx+40*s,cy-60*s,cx+70*s,cy-5*s,cx,cy+40*s); rgba(c,a,x); x.fill()
def arrow_shape(x,x0,y0,x1,y1,c,a,lw=8,head=26):
    poly(x,[(x0,y0),(x1,y1)],c,a,fill=False,lw=lw,close=False)
    ang=math.atan2(y1-y0,x1-x0)
    poly(x,[(x1+math.cos(ang)*head*0.6,y1+math.sin(ang)*head*0.6),(x1+math.cos(ang+2.5)*head,y1+math.sin(ang+2.5)*head),(x1+math.cos(ang-2.5)*head,y1+math.sin(ang-2.5)*head)],c,a)
def clock(x,cx,cy,r,t,a):
    circle(x,cx,cy,r,WHITE,a,fill=False,lw=8)
    for i in range(12):
        ang=i*math.pi/6; poly(x,[(cx+r*0.78*math.cos(ang),cy+r*0.78*math.sin(ang)),(cx+r*0.88*math.cos(ang),cy+r*0.88*math.sin(ang))],WHITE,a*0.7,fill=False,lw=4,close=False)
    for L,sp,lw in ((0.55,1.2,8),(0.75,7,5)):
        ang=t*sp-math.pi/2; poly(x,[(cx,cy),(cx+r*L*math.cos(ang),cy+r*L*math.sin(ang))],GOLD,a,fill=False,lw=lw,close=False)
def ban(x,cx,cy,r,k,a,lw=14):
    if k<=0: return
    glowline(x,arcp(cx,cy,r,-math.pi*0.75,-math.pi*0.75+2*math.pi*cl(k*1.4)),GOLD,a,lw)
    if k>0.6:
        kk=(k-0.6)/0.4; d=r*0.707
        glowline(x,partial([(cx-d,cy-d),(cx+d,cy+d)],kk),GOLD,a,lw)
# ---------------- text sprites (PIL + raqm -> cairo) ----------------
SPR={}
KEEP=[]
FONTS={}
def pfont(size,weight=b'Bold',kind='cairo'):
    k=(size,weight,kind)
    if k not in FONTS:
        path={'cairo':'Cairo.ttf','fa':'fa-brands.ttf','mi':'MaterialIcons.ttf'}[kind]
        f=ImageFont.truetype(ROOT+'/fonts/'+path,size,layout_engine=ImageFont.Layout.RAQM)
        if kind=='cairo': f.set_variation_by_name(weight)
        FONTS[k]=f
    return FONTS[k]
def to_surface(im):
    a=np.asarray(im.convert('RGBA'),np.float32); al=a[...,3:4]/255
    b=np.empty(a.shape,np.uint8); b[...,0]=(a[...,2]*al[...,0]); b[...,1]=(a[...,1]*al[...,0]); b[...,2]=(a[...,0]*al[...,0]); b[...,3]=a[...,3]
    h,w=b.shape[:2]; stride=cairo.ImageSurface.format_stride_for_width(cairo.FORMAT_ARGB32,w)
    buf=bytearray(stride*h); arr=np.frombuffer(buf,np.uint8).reshape(h,stride); arr[:,:w*4]=b.reshape(h,w*4)
    s=cairo.ImageSurface.create_for_data(buf,cairo.FORMAT_ARGB32,w,h,stride); KEEP.append(buf); return s
def sprite(txt,size,col=(255,255,255),weight=b'Bold',glow=None,kind='cairo',rtl=True):
    if LIGHT and kind!='fa':
        if col==(255,255,255): col=FG255
        elif col==(246,196,72): col=(196,138,18)
    k=(txt,size,col,weight,glow,kind)
    if k in SPR: return SPR[k]
    f=pfont(size,weight,kind); kw=dict(direction='rtl',language='ar') if rtl and kind=='cairo' else {}
    bb=f.getbbox(txt,**kw); pad=34; w=bb[2]-bb[0]+2*pad; h=bb[3]-bb[1]+2*pad
    m=Image.new('L',(w,h),0); ImageDraw.Draw(m).text((pad-bb[0],pad-bb[1]),txt,font=f,fill=255,**kw)
    im=Image.new('RGBA',(w,h),(0,0,0,0))
    if glow:
        g=m.filter(ImageFilter.GaussianBlur(14)); gl=Image.new('RGBA',(w,h),glow+(0,)); gl.putalpha(g.point(lambda v:min(255,int(v*0.75)))); im=Image.alpha_composite(im,gl)
    sh=m.filter(ImageFilter.GaussianBlur(5)); shl=Image.new('RGBA',(w,h),(5,12,35,0)); shl.putalpha(sh.point(lambda v:int(v*(0.18 if LIGHT else 0.6))))
    im=Image.alpha_composite(im,shl.transform(shl.size,Image.AFFINE,(1,0,0,0,1,-4)))
    fg=Image.new('RGBA',(w,h),col+(0,)); fg.putalpha(m); im=Image.alpha_composite(im,fg)
    adv=f.getlength(txt,**kw)
    SPR[k]=dict(s=to_surface(im),w=w,h=h,adv=adv,cy=pad+(bb[3]-bb[1])/2)
    return SPR[k]
def blit(x,sp,cx,cy,sc=1,a=1,rot=0):
    if a<=0.003 or sc<=0.001: return
    x.save(); x.translate(cx,cy); x.rotate(rot); x.scale(sc,sc); x.set_source_surface(sp['s'],-sp['w']/2,-sp['h']/2); x.paint_with_alpha(min(1,a)); x.restore()
LOGO=None
def logo_surface(h):
    k=('logo',int(h))
    if k not in SPR:
        im=Image.open(ROOT+'/logo.png').convert('RGBA'); w=int(im.width*h/im.height); SPR[k]=dict(s=to_surface(im.resize((w,int(h)),Image.LANCZOS)),w=w,h=int(h))
    return SPR[k]
# ---------------- scenes (v5: initiatives & impact) ----------------
def ph(i): return P[i]
def wt(i,j): return P[i]['words'][j]['start']
def scene_span(si):
    a=P[TL.SCENES[si][1]]['start']-0.55
    b=P[TL.SCENES[si+1][1]]['start']-0.55 if si+1<len(TL.SCENES) else OUTRO
    return a,b
def S_(v): return max(1e-3,v)
def bulb(x,cx,cy,s,lit,a,t=0):
    if a<=0 or s<=0.01: return
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    if lit>0:
        radial(x,0,-40,260,GOLD,0.45*lit*a)
        for i in range(10):
            ang=-math.pi/2+(i-4.5)*0.32; r0=150; r1=150+40*lit+8*math.sin(t*6+i)
            poly(x,[(r0*math.cos(ang),-40+r0*math.sin(ang)),(r1*math.cos(ang),-40+r1*math.sin(ang))],GOLD2,a*lit,fill=False,lw=7,close=False)
    x.new_path(); x.arc(0,-40,105,math.radians(140),math.radians(40)+2*math.pi*0); 
    x.new_path(); x.arc(0,-40,105,math.radians(135),math.radians(405)); x.line_to(48,90); x.line_to(-48,90); x.close_path()
    path=x.copy_path(); rgba(mix(CARD,GOLD2,lit),a,x); x.fill()
    x.append_path(path); x.set_line_width(8); rgba(WHITE,a,x); x.stroke()
    for k in range(3): rrect(x,-50+k*4,98+k*22,100-k*8,16,8,WHITE,a)
    poly(x,[(-25,60),(-12,0),(0,30),(12,0),(25,60)],NAVY1 if lit>0.5 else WHITE,a*0.8,fill=False,lw=5,close=False)
    x.restore()
def check(x,cx,cy,s,k,c,a,lw=8):
    if k>0: glowline(x,partial([(cx-22*s,cy),(cx-6*s,cy+16*s),(cx+24*s,cy-18*s)],k),c,a,lw)
def magnifier(x,cx,cy,s,a):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    circle(x,0,0,80,CARD,a*0.8); circle(x,0,0,80,WHITE,a,fill=False,lw=12)
    poly(x,[(58,58),(130,130)],GOLD,a,fill=False,lw=24,close=False)
    q=sprite("؟",110,(246,196,72),b'Black'); blit(x,q,0,4,1,a)
    x.restore()
def trophy(x,cx,cy,s,a,t):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    radial(x,0,-20,240,GOLD,0.35*a)
    x.new_path(); x.move_to(-90,-120); x.line_to(90,-120); x.curve_to(90,10,40,50,0,55); x.curve_to(-40,50,-90,10,-90,-120); x.close_path(); rgba(GOLD,a,x); x.fill()
    for sg in (-1,1):
        x.new_path(); x.arc(sg*92,-70,38,math.pi/2 if sg>0 else -math.pi/2, -math.pi/2 if sg>0 else math.pi/2) if False else None
        x.new_path(); x.arc_negative(sg*90,-75,36,math.pi*0.5,math.pi*1.5) if sg<0 else x.arc(sg*90,-75,36,-math.pi*0.5,math.pi*0.5)
        x.set_line_width(12); rgba(GOLD,a,x); x.stroke()
    rrect(x,-14,50,28,50,6,GOLD,a); rrect(x,-60,96,120,26,10,GOLD2,a); rrect(x,-75,118,150,22,8,WHITE,a)
    poly(x,star_pts(0,-50,32,rot=-math.pi/2),WHITE,a)
    for i in range(5):
        ang=t*0.8+i*1.26; r=170+10*math.sin(t*3+i); poly(x,star_pts(r*math.cos(ang),-30+r*0.6*math.sin(ang),10,rot=t+i),GOLD2,a*0.8)
    x.restore()
def tile(x,cx,cy,w,h,a,active):
    rrect(x,cx-w/2,cy-h/2+8,w,h,28,(0,0,0),0.25*a); rrect(x,cx-w/2,cy-h/2,w,h,28,CARD,a)
    rrect(x,cx-w/2,cy-h/2,w,h,28,GOLD if active else (0.35,0.47,0.75),a,fill=False,lw=5 if active else 2.5)
def num_node(x,cx,cy,r,n,a,active,k=1):
    if k<=0: return
    rr=r*k*(1.18 if active else 1)
    if active: radial(x,cx,cy,rr*2.6,GOLD,0.35*a)
    circle(x,cx,cy,rr,GOLD if active else CARD,a); circle(x,cx,cy,rr,WHITE if not active else GOLD2,a,fill=False,lw=4)
    sp=sprite('٠١٢٣٤٥'[n],int(r*1.1),(14,32,80) if active else (255,255,255),b'Black'); blit(x,sp,cx,cy-r*0.08,k*(1.18 if active else 1),a)
def mi(code,size,col=(255,255,255)): return sprite(chr(code),size,col,kind='mi',rtl=False)
def pop_ring(x,cx,cy,r,k,a):
    if STYLE!='minimal': return
    kk=cl(k)
    if 0.05<kk<0.999: circle(x,cx,cy,r*(0.9+0.7*kk),GOLD,a*0.7*(1-kk),fill=False,lw=5)
def chip(x,txt,cx,cy,k,a,gold=False,icon=None,fs=40):
    if k<=0: return
    sp=sprite(txt,fs,(14,32,80) if gold else (255,255,255),b'Bold'); w=sp['adv']+60+(56 if icon else 0); h=fs+34
    if STYLE=='minimal' and 0.05<cl(k)<0.999: rrect(x,cx-w/2*(1+0.25*cl(k)),cy-h/2*(1+0.6*cl(k)),w*(1+0.25*cl(k)),h*(1+0.6*cl(k)),h,GOLD,a*0.7*(1-cl(k)),fill=False,lw=4)
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k))
    rrect(x,-w/2,-h/2+6,w,h,h/2,(0,0,0),0.25*a); rrect(x,-w/2,-h/2,w,h,h/2,GOLD if gold else CARD,a)
    if not gold: rrect(x,-w/2,-h/2,w,h,h/2,GOLD,a,fill=False,lw=3)
    if icon: ic=mi(icon,fs+4,(14,32,80) if gold else (246,196,72)); blit(x,ic,w/2-38,0,1,a); blit(x,sp,-28,-3,1,a)
    else: blit(x,sp,0,-3,1,a)
    x.restore()
def icon_disc(x,code,cx,cy,r,k,a,gold=False,glow=0):
    if k<=0: return
    if glow>0: radial(x,cx,cy,r*2.6*k,GOLD,0.4*glow*a)
    pop_ring(x,cx,cy,r,k,a)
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

RING=[(0.25,0.55,1.0),(0.6,0.35,0.98),(1.0,0.38,0.62),(0.3,0.85,1.0)]
def ring(x,cx,cy,r,a,t,lw=16,glow=1):
    if a<=0 or r<=1: return
    if glow: radial(x,cx,cy,r*2.2,(0.55,0.4,1.0),0.35*a*glow)
    n=72
    for i in range(n):
        u=i/n; c0=RING[int(u*4)%4]; c1=RING[(int(u*4)+1)%4]; f=(u*4)%1; col=mix(c0,c1,f)
        a0=t*0.8+u*2*math.pi; a1=a0+2*math.pi/n+0.01
        x.new_path(); x.arc(cx,cy,r,a0,a1); x.set_line_width(lw); rgba(col,a,x); x.stroke()
def phone_frame(x,cx,cy,s,a):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    rrect(x,-250,-420,500,840,56,(0,0,0),0.3*a); rrect(x,-250,-430,500,840,56,(0.93,0.95,0.98,1),a)
    rrect(x,-230,-410,460,800,40,(0.97,0.98,1.0,1),a)
    x.restore()
# ---------------- v22 scenes: Muse in WhatsApp ----------------
FUR=(0.60,0.58,0.94); FUR2=(0.76,0.74,0.99); BELLY=(0.92,0.91,1.0,1)
MUSEIMG={}
def muse_surf(kind):
    if kind not in MUSEIMG:
        im=Image.open(ROOT+'/muse/'+('face_s.png' if kind=='face' else 'laptop.png')).convert('RGBA'); MUSEIMG[kind]=dict(s=to_surface(im),w=im.width,h=im.height)
    return MUSEIMG[kind]
def fluffy(x,cx,cy,r,a,t,blink=True,wave=0.0,kind='face',ring_=True):
    """Muse character image (supplied by the user) inside a round badge"""
    if a<=0 or r<=2: return
    cy=cy+r*0.03*math.sin(t*2.5)
    if ring_: radial(x,cx,cy,r*1.9,LGOLD,0.28*a)
    circle(x,cx,cy+r*0.06,r*1.04,(0,0,0),0.12*a)
    m=muse_surf(kind); sc=2*r/min(m['w'],m['h'])
    x.save(); x.new_path(); x.arc(cx,cy,r,0,2*math.pi); x.clip()
    x.translate(cx,cy); x.scale(sc,sc); x.set_source_surface(m['s'],-m['w']/2,-m['h']/2); x.paint_with_alpha(min(1,a)); x.restore()
    if ring_: circle(x,cx,cy,r,LGOLD,a,fill=False,lw=max(3,r*0.05))
def sparkles(x,cx,cy,R,a,t,n=8):
    for i in range(n):
        ang=t*0.6+i*2*math.pi/n; rr=R+14*math.sin(t*3+i)
        poly(x,star_pts(cx+rr*math.cos(ang),cy+rr*math.sin(ang),12+5*(i%2),rot=t+i),GOLD,a*(0.5+0.5*math.sin(t*4+i)))
def card(x,cx,cy,w,h,a,hl=0):
    rrect(x,cx-w/2+6,cy-h/2+12,w,h,34,(0,0,0),0.08*a); rrect(x,cx-w/2,cy-h/2,w,h,34,RAWWHITE,a)
    rrect(x,cx-w/2,cy-h/2,w,h,34,mix((0.85,0.87,0.93,1),LGOLD,hl),a,fill=False,lw=3+3*hl)
CMDS=[("نظّم أسبوعي",0xebcc),("جهّز استطلاعًا",0xe801),("اكتب تذكيرًا",0xe7f4),("خطّط درسًا",0xe80c)]
def result(x,i,k,a,t,t0):
    if i==0:   # weekly schedule
        days=["أحد","اثنين","ثلاثاء","أربعاء","خميس"]
        for d in range(5):
            cx=200-d*100; kk=eo(seg(t,t0+d*0.12,t0+0.4+d*0.12))
            blit(x,sprite(days[d],22,(14,32,80),b'Bold'),cx,-60,1,a*kk)
            for r_ in range(3):
                pr=(d+r_)%3; col=[LGOLD,LBLUE,(0.75,0.82,0.95,1)][pr]
                kb=back(seg(t,t0+0.5+(d*3+r_)*0.06,t0+0.8+(d*3+r_)*0.06))
                if kb>0:
                    x.save(); x.translate(cx,0+r_*70); x.scale(S_(kb),S_(kb)); rrect(x,-42,-28,84,56,12,col,a)
                    blit(x,sprite("٠١٢٣"[pr+1],26,(255,255,254) if pr==1 else (14,32,80),b'Black'),0,-2,1,a); x.restore()
    elif i==1:  # poll
        blit(x,sprite("موعد اجتماع أولياء الأمور",32,(14,32,80),b'Black'),0,-60,1,a)
        for j,(lab,v) in enumerate((("الأحد ٧ مساءً",0.62),("الإثنين ٦ مساءً",0.25),("الثلاثاء ٨ مساءً",0.13))):
            yy=10+j*85; kk=eo(seg(t,t0+0.3+j*0.15,t0+0.7+j*0.15)); kv=eo(seg(t,t0+1.2,t0+2.4))
            rrect(x,-330,yy-32,660,64,20,(0.95,0.96,1.0,1),a*kk)
            rrect(x,-330,yy-32,660*v*kv,64,20,LGOLD if j==0 else (0.82,0.87,0.97,1),a*kk)
            circle(x,295,yy,14,(1,1,1,1),a*kk); circle(x,295,yy,14,LBLUE,a*kk,fill=False,lw=4)
            if j==0: circle(x,295,yy,7,LBLUE,a*kk*kv)
            blit(x,sprite(lab,28,(14,32,80),b'Bold'),120,yy-2,1,a*kk)
            blit(x,sprite(f"{int(v*100*kv)}%",26,(14,32,80),b'Black',rtl=False),-280,yy-2,1,a*kk*kv)
    elif i==2:  # reminder message
        kk=back(seg(t,t0,t0+0.5))
        x.save(); x.translate(0,80); x.scale(S_(kk),S_(kk))
        rrect(x,-330,-120,660,250,30,(0.85,0.97,0.88,1),a)
        blit(x,mi(0xe7f4,48,(200,140,20)),270,-70,1,a)
        lines=["تذكير لطيف 🌷","اختبار الرياضيات يوم الأربعاء","بالتوفيق لأبنائنا جميعًا"]
        lines=[l.replace(" 🌷","") for l in lines]
        for j,l in enumerate(lines):
            sp=sprite(l,30 if j else 34,(14,32,80),b'Black' if j==0 else b'Bold'); typed(x,sp,220,-70+j*60,seg(t,t0+0.4+j*0.6,t0+1.0+j*0.6),a)
        ks=back(seg(t,t0+2.4,t0+2.8))
        if ks>0: circle(x,-280,90,34*ks,LBLUE,a); blit(x,mi(0xe163,36),-280,90,ks,a)
        x.restore()
    else:      # lesson plan
        segs=[("تمهيد",2,LBLUE),("نشاط",5,LGOLD),("ختام",3,(0.6,0.8,0.65))]
        x0=330
        for j,(lab,m,col) in enumerate(segs):
            w_=660*m/10; kk=eo(seg(t,t0+0.3+j*0.4,t0+0.8+j*0.4))
            rrect(x,x0-w_*kk,10,w_*kk-6,90,18,col,a)
            if kk>0.5:
                blit(x,sprite(lab,30,(255,255,254) if j==0 else (14,32,80),b'Black'),x0-w_/2,42,1,a)
                blit(x,sprite(f"{'٠١٢٣٤٥'[m]} د",26,(14,32,80),b'Bold'),x0-w_/2,140,1,a)
            x0-=w_
        kt=back(seg(t,t0+1.6,t0+2.1))
        if kt>0: icon_disc(x,0xe425,0,-70,52,kt,a,gold=True)
def L4(c): return (c[0],c[1],c[2],1)
WA_G=L4((0.0,0.66,0.52)); WA_OUT=L4((0.85,0.99,0.83)); WA_IN=L4((1,1,1)); WA_BG=L4((0.94,0.91,0.86)); WA_HDR=L4((1,1,1)); WA_GRAY=(102,119,129); WA_TXT=(17,27,33)
def wa_phone(x,a):
    rrect(x,-262,-452,524,864,60,(0,0,0),0.18*a); rrect(x,-260,-460,520,860,60,L4((0.12,0.13,0.16)),a)
    rrect(x,-244,-444,488,828,46,WA_BG,a)
def wa_wall(x,a,t):
    x.save(); x.new_path(); x.rectangle(-244,-330,488,640); x.clip()
    for r_ in range(9):
        for c_ in range(6):
            px=-230+c_*90+(r_%2)*45; py=-320+r_*75
            k=(r_*7+c_*3)%4
            if k==0: circle(x,px,py,9,L4((0.85,0.81,0.74)),a,fill=False,lw=2)
            elif k==1: poly(x,star_pts(px,py,9),L4((0.86,0.82,0.75)),a,fill=False,lw=2)
            elif k==2: rrect(x,px-8,py-6,16,12,3,L4((0.86,0.82,0.75)),a,fill=False,lw=2)
            else: heart(x,px,py,0.18,L4((0.87,0.83,0.77)),a)
    x.restore()
def ticks(x,cx,cy,a,blue=True):
    col=L4((0.2,0.6,0.95)) if blue else L4((0.6,0.6,0.6))
    for dx in (0,8): poly(x,[(cx-10+dx,cy),(cx-5+dx,cy+5),(cx+4+dx,cy-6)],col,a,fill=False,lw=2.5,close=False)
def wa_header(x,a,t,typing=0):
    rrect(x,-244,-444,488,116,46,WA_HDR,a); x.rectangle(-244,-380,488,52); rgba(WA_HDR,a,x); x.fill()
    poly(x,[(-244,-328),(244,-328)],L4((0.88,0.88,0.88)),a,fill=False,lw=2,close=False)
    blit(x,mi(0xe5c8,40,WA_TXT),210,-376,1,a)  # back arrow (RTL: right side)
    fluffy(x,150,-376,30,a,t,ring_=False)
    blit(x,sprite("Muse",32,WA_TXT,b'Bold',rtl=False),82,-390,1,a)
    sub="يكتب…" if typing>0.5 else "متصل"
    blit(x,sprite(sub,22,(0,168,132) if typing>0.5 else WA_GRAY,b'Regular'),90,-360,1,a)
    for j,ic in enumerate((0xe0b0,0xe04b)): blit(x,mi(ic,34,WA_TXT),-200+j*60,-376,1,a)
def wa_input(x,a,t,txt=None,prog=0):
    rrect(x,-232,316,392,64,32,WA_HDR,a)
    if txt and prog>0:
        sp=sprite(txt,28,WA_TXT,b'Regular'); typed(x,sp,140,346,prog,a)
    else:
        blit(x,sprite("مراسلة",26,WA_GRAY,b'Regular'),110,346,1,a)
    circle(x,-202+390+0,348,0,WA_G,0)
    circle(x,-210+0,348,0,WA_G,0)
    circle(x,200,348,30,WA_G,a)
    blit(x,mi(0xe163 if (txt and prog>0) else 0xe029,32,(255,255,254)),200,348,1,a)
def wa_bubble(x,side,x0,y0,w,h,a,col=None):
    col=col or (WA_OUT if side=='out' else WA_IN)
    rrect(x,x0,y0+2,w,h,16,(0,0,0),0.06*a); rrect(x,x0,y0,w,h,16,col,a)
    if side=='out': poly(x,[(x0+w-6,y0),(x0+w+14,y0),(x0+w-2,y0+18)],col,a)
    else: poly(x,[(x0+6,y0),(x0-14,y0),(x0+2,y0+18)],col,a)
def phone_list(x,cx,cy,s,a,t,kpop):
    x.save(); x.translate(cx,cy); x.scale(S_(s),S_(s))
    wa_phone(x,a); rrect(x,-244,-444,488,828,46,WA_HDR,a)
    blit(x,sprite("واتساب",40,(0,168,132),b'Black'),130,-386,1,a)
    for j,ic in enumerate((0xe412,0xe5d4)): blit(x,mi(ic,34,WA_TXT),-200+j*55,-386,1,a)
    rrect(x,-224,-344,448,52,26,L4((0.94,0.95,0.95)),a); blit(x,sprite("البحث",24,WA_GRAY,b'Regular'),150,-319,1,a); blit(x,mi(0xe8b6,28,WA_GRAY),200,-318,1,a)
    names=["قروب المعلمين","أم سارة","الإدارة","قروب العائلة","أ. نورة","فريق التدريب"]
    msgs=["تم رفع الدرجات","شكرًا أستاذة","اجتماع الأحد","صباح الخير","تمام","الملف جاهز"]
    cols=[(0.7,0.78,0.9,1),(0.85,0.8,0.7,1),(0.75,0.85,0.8,1)]
    for j in range(6):
        y=-240+j*92
        circle(x,190,y,32,cols[j%3],a)
        blit(x,sprite(names[j],26,WA_TXT,b'Bold'),140-sprite(names[j],26,WA_TXT,b'Bold')['adv']/2,y-16,1,a)
        blit(x,sprite(msgs[j],22,WA_GRAY,b'Regular'),140-sprite(msgs[j],22,WA_GRAY,b'Regular')['adv']/2,y+16,1,a)
        blit(x,sprite(["٩:٤١","٩:٣٠","أمس","أمس","الأحد","السبت"][j],20,(0,168,132) if j<2 else WA_GRAY,b'Regular'),-200,y-16,1,a)
        if j<2: circle(x,-200,y+16,13,WA_G,a); blit(x,sprite("٢" if j==0 else "١",18,(255,255,254),b'Bold'),-200,y+15,1,a)
    rrect(x,-244,300,488,84,0,WA_HDR,a); poly(x,[(-244,300),(244,300)],L4((0.9,0.9,0.9)),a,fill=False,lw=2,close=False)
    for j,(ic,lab) in enumerate(((0xe0b7,"الدردشات"),(0xe923,"المستجدات"),(0xf233,"المجتمعات"),(0xe0b0,"المكالمات"))):
        xx=180-j*120; blit(x,mi(ic,32,WA_TXT),xx,326,1,a); blit(x,sprite(lab,17,WA_TXT,b'Regular'),xx,360,1,a)
    rrect(x,-215,190,86,86,24,WA_G,a); blit(x,mi(0xe266,42,(255,255,254)),-172,233,1,a)
    if kpop>0:
        kk=back(kpop)
        for j in range(2):
            pr=((t*0.9+j/2)%1); circle(x,-172,120,44+pr*50,LGOLD,(1-pr)*0.6*a*cl(kpop),fill=False,lw=4)
        fluffy(x,-172,120,42*kk,a,t,ring_=False); circle(x,-172,120,42*kk,(1,1,1,1),a,fill=False,lw=4)
    x.restore()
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

def wa_out(x,txt,y0,k,blue=True):
    sp=sprite(txt,30,WA_TXT,b'Bold'); w_=sp['adv']+110; y=y0+lerp(40,0,eo(k))
    wa_bubble(x,'out',218-w_,y,w_,62,eo(k)); blit(x,sp,218-w_/2+20,y+28,1,eo(k))
    blit(x,sprite("٩:٤١",18,WA_GRAY,b'Regular'),218-w_+44,y+44,1,eo(k)); ticks(x,218-w_+82,y+44,eo(k),blue=blue)
def typing_bubble(x,y,t):
    wa_bubble(x,'in',-218,y,110,56,1)
    for j in range(3): circle(x,-188+j*25,y+28,7,L4((0.6,0.62,0.65)),0.4+0.6*abs(math.sin(t*8-j)))
# ---------- scene 1: before / after ----------
def scene_1(x,t):
    s0,s1=ph(0)['start'],ph(1)['start']
    k=eo(seg(t,s0-0.3,s0+0.3))
    X=-540; Y=-650
    rrect(x,X+540,Y+170,480,800,30,L4((0.96,0.93,0.92)),k); rrect(x,X+60,Y+170,480,800,30,L4((0.93,0.96,0.99)),k)
    poly(x,[(0,Y+170),(0,Y+970)],LGOLD,k,fill=False,lw=5,close=False)
    blit(x,sprite("قبل",50,(170,60,60),b'Black'),250,Y+225,1,k)
    kb=eo(seg(t,s1-0.3,s1+0.2))
    blit(x,sprite("بعد",50,(37,84,169),b'Black'),-250,Y+225,1,k*(0.35+0.65*kb))
    # BEFORE: clock + papers + writing hand
    clock(x,250,Y+370,62,t*(4 if t<s1 else 0.3),k)
    for j in range(4):
        dx=(j-1.5)*10; dy=j*-8
        poly(x,[(150+dx,Y+520+dy),(330+dx,Y+520+dy),(370+dx,Y+560+dy),(370+dx,Y+800+dy),(150+dx,Y+800+dy)],L4((1,1,1)),k); poly(x,[(150+dx,Y+520+dy),(330+dx,Y+520+dy),(370+dx,Y+560+dy),(370+dx,Y+800+dy),(150+dx,Y+800+dy)],L4((0.75,0.78,0.85)),k,fill=False,lw=3)
    pr=cl((t-s0)*0.3)
    for j in range(5):
        L_=lerp(0,150,cl(pr*5-j)); poly(x,[(340,Y+570+j*40),(340-L_,Y+570+j*40)],L4((0.3,0.35,0.5)),k,fill=False,lw=4,close=False)
    if t<s1+0.3: hand(x,340-150*((pr*5)%1)+5*math.sin(t*14),Y+610+40*min(4,int(pr*5)),0.5,k*(1-seg(t,s1,s1+0.3)),rot=0.3)
    kt=back(seg(t,ph(0)['words'][-1]['start']-0.2,ph(0)['words'][-1]['start']+0.3))
    if kt>0:
        x.save(); x.translate(250,Y+905); x.scale(S_(kt),S_(kt)); rrect(x,-110,-36,220,72,36,L4((0.98,0.88,0.88)),k); blit(x,sprite("ساعة!",38,(170,60,60),b'Black'),0,-3,1,k); x.restore()
    # AFTER: phone with one command + done
    x.save(); x.translate(-250,Y+580); x.scale(0.66,0.66); a=k*(0.35+0.65*kb)
    wa_phone(x,a); wa_wall(x,a,t); wa_header(x,a,t,1 if s1+0.6<t<s1+1.0 else 0); wa_input(x,a,t,None,0)
    if t>s1-0.1:
        wa_out(x,"نظّم أسبوعي",-290,seg(t,s1-0.1,s1+0.2))
        if s1+0.4<t<s1+0.9: typing_bubble(x,-200,t)
        kr=seg(t,s1+0.9,s1+1.2)
        if kr>0:
            kk=back(kr); x.save(); x.translate(-218,-200); x.scale(S_(kk),S_(kk)); wa_bubble(x,'in',0,0,436,300,1)
            x.save(); x.translate(218,90); x.scale(0.6,0.6); result(x,0,1,1,t,s1+1.0); x.restore(); x.restore()
    x.restore()
    kd=back(seg(t,s1+1.6,s1+2.0))
    if kd>0:
        x.save(); x.translate(-250,Y+905); x.scale(S_(kd),S_(kd)); rrect(x,-120,-36,240,72,36,L4((0.88,0.93,1.0)),1); blit(x,sprite("ثوانٍ ✔".replace(' ✔',''),38,(37,84,169),b'Black'),0,-3,1,1); x.restore()
        pop_ring(x,-250,Y+905,120,kd,1)
# ---------- scene 2: one continuous shot: tap Muse -> chat -> 4 commands ----------
PAIR=470
REPLY=['هذا جدول أسبوعك حسب الأولوية:','جهّزت لك الاستطلاع:','رسالة التذكير جاهزة للإرسال:','خطة نشاط تفاعلي ١٠ دقائق:']
def scene_2(x,t):
    s2,s3,s4=ph(2)['start'],ph(3)['start'],ph(4)['start']
    wtap=wt(2,len(ph(2)['words'])-3)
    tz0=wtap+0.5; tz1=tz0+0.7
    x.save(); x.translate(0,-30)
    if t<tz1:
        z=eio(seg(t,tz0,tz1)); s=lerp(0.92,3.0,z); fx,fy=-172,120
        k=back(seg(t,s2-0.3,s2+0.3))
        x.scale(S_(s*k),S_(s*k)); x.translate(-fx*z*0.95,-fy*z*0.95)
        hidden_list(x,1,t,seg(t,s2,s2+0.5))
        hm=eo(seg(t,wtap-1.0,wtap-0.3)); p=seg(t,wtap-0.3,wtap+0.1)
        if hm>0: hand(x,lerp(80,-150,hm),lerp(460,150,hm),0.9,(1-z)*hm,press=math.sin(math.pi*p))
        ripple(x,-172,120,seg(t,wtap-0.1,wtap+0.4),1-z)
        x.restore(); return
    zi=1-eio(seg(t,tz1,tz1+0.5)); x.scale(lerp(1,1.5,zi),lerp(1,1.5,zi))
    cur=-1
    for i in range(4):
        if t>=ph(4+i)['start']-0.2: cur=i
    typing=0
    for i in range(4):
        t0=ph(4+i)['start']
        if t0+1.4<t<t0+2.3: typing=1
    if tz1+0.4<t<tz1+0.9: typing=1
    wa_phone(x,1); wa_wall(x,1,t)
    scroll=250*eio(seg(t,s4-0.2,s4+0.4))
    for i in range(1,4): scroll+=PAIR*eio(seg(t,ph(4+i)['start']-0.2,ph(4+i)['start']+0.4))
    x.save(); x.new_path(); x.rectangle(-244,-328,488,636); x.clip()
    # greeting
    gy=-300-scroll
    if tz1+0.4<t<tz1+0.9: typing_bubble(x,gy,t)
    kg=seg(t,tz1+0.9,tz1+1.2)
    if kg>0:
        kk=back(kg); x.save(); x.translate(-218,gy); x.scale(S_(kk),S_(kk)); wa_bubble(x,'in',0,0,400,96,1)
        s_=sprite("أهلًا! أنا Muse",28,WA_TXT,b'Black'); blit(x,s_,380-s_['adv']/2,30,1,1)
        s_=sprite("وكيلك الذكي… كيف أساعدك؟",24,WA_TXT,b'Regular'); blit(x,s_,380-s_['adv']/2,66,1,1); x.restore()
    # quick command chips (phrase 3)
    for j,(lab,ic) in enumerate(CMDS):
        kc=back(seg(t,s3+0.2+j*0.25,s3+0.6+j*0.25))
        if kc>0:
            cy=gy+130+j*62; sp=sprite(lab,26,(37,84,169),b'Bold'); w_=sp['adv']+80
            x.save(); x.translate(-218+w_/2,cy+24); x.scale(S_(kc),S_(kc))
            rrect(x,-w_/2,-24,w_,48,24,L4((1,1,1)),1); rrect(x,-w_/2,-24,w_,48,24,L4((0.75,0.82,0.95)),1,fill=False,lw=2)
            blit(x,mi(ic,26,(37,84,169)),w_/2-26,0,1,1); blit(x,sp,-14,-2,1,1); x.restore()
    for i in range(cur+1):
        t0=ph(4+i)['start']; base=-300+i*PAIR+380-scroll
        sent=seg(t,t0+0.9,t0+1.2)
        if sent>0: wa_out(x,CMDS[i][0],base,sent,blue=t>t0+1.6)
        if t0+1.4<t<t0+2.3: typing_bubble(x,base+90,t)
        kr=seg(t,t0+2.2,t0+2.6)
        if kr>0:
            k=back(kr); x.save(); x.translate(-218,base+90); x.scale(S_(k),S_(k)); wa_bubble(x,'in',0,0,436,330,1)
            rs=sprite(REPLY[i],26,WA_TXT,b'Bold'); blit(x,rs,410-rs['adv']/2,34,1,1)
            x.save(); x.translate(218,(150 if i!=2 else 70)); x.scale(0.6,0.6); result(x,i,1,1,t,t0+2.4); x.restore()
            blit(x,sprite("٩:٤٢",18,WA_GRAY,b'Regular'),40,310,1,1); x.restore()
    x.restore()
    wa_header(x,1,t,typing)
    if cur>=0:
        t0=ph(4+cur)['start']; pr=seg(t,t0+0.05,t0+0.8)
        wa_input(x,1,t,CMDS[cur][0] if t<t0+0.95 else None,pr)
        hk=seg(t,t0-0.3,t0)*(1-seg(t,t0+1.2,t0+1.5))
        if hk>0:
            tap=abs(math.sin(t*14)) if t<t0+0.8 else math.sin(math.pi*seg(t,t0+0.85,t0+1.1))
            px=lerp(40,200,eo(seg(t,t0+0.75,t0+0.9))) if t>t0+0.75 else 40+30*math.sin(t*9)
            hand(x,px,355+40*(1-hk),0.75,hk,press=tap)
        ripple(x,200,348,seg(t,t0+0.9,t0+1.35),1)
        rrect(x,-85,-506,170,52,26,LBLUE,1); blit(x,sprite(f"{'٠١٢٣٤'[cur+1]} من ٤",28,(255,255,254),b'Black'),0,-482,1,1)
    else: wa_input(x,1,t,None,0)
    x.restore()
# ---------- scene 3: works with Meta AI + no student data ----------
def scene_3(x,t):
    s8=ph(8)['start']; w=lambda j:wt(8,j)
    k=back(seg(t,s8-0.2,s8+0.4))
    fluffy(x,210,-260,105*k,1,t)
    kr=back(seg(t,w(4)-0.3,w(4)+0.2)); ring(x,-210,-260,95*kr,1,t,lw=18,glow=0.3)
    ke=back(seg(t,w(2)-0.2,w(2)+0.2))
    if ke>0: circle(x,0,-260,42*ke,LGOLD,1); blit(x,sprite("=",54,(14,32,80),b'Black',rtl=False),0,-264,ke,1)
    for j,(lab,ic) in enumerate(CMDS):
        kc=back(seg(t,w(0)+0.3+j*0.12,w(0)+0.7+j*0.12)); chip(x,lab,(1-2*(j%2))*170,-60+(j//2)*90,kc,1,gold=(j%2==0),icon=ic,fs=30)
    kd=back(seg(t,w(-3)-0.2,w(-3)+0.3))
    if kd>0:
        icon_disc(x,0xe80c,0,260,80,kd,1); ban(x,0,260,108,seg(t,w(-2)-0.1,w(-2)+0.4),1,lw=10)
        blit(x,sprite("بيانات الطلاب",30,(14,32,80),b'Bold'),0,385,kd,1)
# ---------- scene 4: CTA + hero ----------
def scene_4(x,t):
    s9=ph(9)['start']; w=lambda j:wt(9,j)
    fin=eio(seg(t,VEND+0.1,VEND+0.7))
    k=seg(t,s9-0.15,s9+0.4)
    if k>0 and fin<1:
        a=eo(k)*(1-fin)
        icon_disc(x,0xe866,200,-220,90,back(k),a,gold=True,glow=0.8)
        kb=back(seg(t,w(1)-0.2,w(1)+0.3)); pr=seg(t,w(1)+0.2,w(1)+0.5)
        if kb>0:
            x.save(); x.translate(-180,-220); sc=kb*(1-0.08*math.sin(pr*math.pi)); x.scale(S_(sc),S_(sc))
            rrect(x,-150,-50,300,100,50,LBLUE,a); blit(x,sprite("جرّب الآن",40,(255,255,254),b'Black'),0,-4,1,a); x.restore()
            hand(x,-150,-200,0.7,a,press=math.sin(math.pi*pr),rot=-0.3)
        kd=seg(t,w(3)-0.3,VEND+1)
        if kd>0:
            fluffy(x,0,140,100*back(kd),a,t,kind='laptop')
            icon_disc(x,0xe0b7,150,40,44,back(kd),a,gold=True)
    if fin>0:
        a=fin*(1-eio(seg(t,OUTRO-0.3,OUTRO+0.2)))
        e0=back(seg(t,VEND+0.1,VEND+0.8))
        sparkles(x,0,-160,250,a,t,10)
        fluffy(x,0,-160,150*e0,a,t)
        for j,(lab,ic) in enumerate(CMDS):
            kk=back(seg(t,VEND+0.4+j*0.12,VEND+0.8+j*0.12)); ang=math.pi*(1.1+j*0.27)
            icon_disc(x,ic,300*math.cos(ang+math.pi),-160+260*math.sin(ang+math.pi)*-1,46,kk,a,gold=(j%2==0))
        e1=eo(seg(t,VEND+0.9,VEND+1.5)); e2=eo(seg(t,VEND+1.2,VEND+1.8))
        blit(x,sprite("ساعة من العمل… بأمر واحد",64,(255,255,255),b'Black'),0,180+(1-e1)*30,1,a*e1)
        blit(x,sprite("٤ أوامر جرّبها مع Muse",56,(246,196,72),b'Black'),0,290+(1-e2)*30,1,a*e2)
        blit(x,sprite("الصورة: Meta",22,(120,120,130),b'Regular'),0,390,1,a*0.7*e2)
SCENE_FN=[scene_1,scene_2,scene_3,scene_4]
def OVERLAY(x,t): pass




# ---------------- kinetic typography ----------------
TEXT_Y=1330
def kinetic(x,t):
    for i,p in enumerate(P):
        nxt=P[i+1]['start']-0.12 if i+1<len(P) else VEND+0.15
        if t<p['start']-0.3 or t>nxt+0.05: continue
        words=p['words']; sps=[]
        for w in words:
            lat=bool(re.search('[A-Za-z]',w['word']))
            big=(i==0 and STYLE=='minimal')
            if big:
                kc=(37,84,169) if w['key'] else (255,255,255)
                sps.append(sprite(w['word'],118,kc,b'Black',rtl=not lat)); continue
            if w['key']:
                kc={'minimal':(37,84,169),'paper':(14,32,80),'cinema':(255,214,110)}.get(STYLE,(14,32,80))
                sps.append(sprite(w['word'],98,kc,b'Black',rtl=not lat,glow=(245,165,30) if STYLE=='cinema' else None))
            else: sps.append(sprite(w['word'],90,(255,255,255),b'Bold',rtl=not lat))
        gap=30; lines=[[]]; lw=[0]
        for w,sp in zip(words,sps):
            ex=40 if w['key'] else 0
            if lines[-1] and lw[-1]+gap+sp['adv']+ex>960: lines.append([]); lw.append(0)
            lw[-1]+=(gap if lines[-1] else 0)+sp['adv']+ex; lines[-1].append((w,sp))
        lh=150 if not (i==0 and STYLE=='minimal') else 175; y0=TEXT_Y-(len(lines)-1)*lh/2
        if i==0 and STYLE=='minimal':
            sw=seg(t,p['start']-0.35,p['start']+0.45)
            if 0<sw<1:
                e1=eo(cl(sw*1.6)); e2=eio(cl(sw*1.6-0.6))
                xa=lerp(W,60,e1); xb=lerp(W,60,e2)
                rrect(x,min(xa,xb),TEXT_Y-90,max(0.1,abs(xb-xa)) if xb>xa else max(0.1,(W-60)-(xa-60)-(W-xb)),14,7,GOLD,0.0)
                rrect(x,xa,TEXT_Y-(len(lines)-1)*lh/2-100,max(1,xb-xa+ (W-60-xa)*(1-e2)),10,5,GOLD,0.9)
                rrect(x,60+(xa-60)*0+ (W-60-(W-60))*0, TEXT_Y+(len(lines)-1)*lh/2+92, max(1,(W-120)*e1*(1-e2)),10,5,LBLUE,0.9)
        if STYLE=='paper':
            ga=eo(seg(t,p['start']-0.3,p['start']))*(1-eo(seg(t,nxt-0.2,nxt+0.05)))
            if ga>0:
                ph_=len(lines)*lh+40; x.save(); x.translate(540,y0-lh/2-20+ph_/2); x.rotate(-0.015+0.03*(i%2))
                x.rectangle(-470+8,-ph_/2+12,940,ph_); x.set_source_rgba(0,0,0,0.12*ga); x.fill()
                x.rectangle(-470,-ph_/2,940,ph_); x.set_source_rgba(1,0.99,0.96,0.92*ga); x.fill()
                for sx in (-380,380):
                    x.save(); x.translate(sx,-ph_/2); x.rotate(0.25 if sx<0 else -0.25); x.rectangle(-60,-18,120,36); x.set_source_rgba(0.95,0.85,0.55,0.75*ga); x.fill(); x.restore()
                x.restore()
        if STYLE=='cinema':
            ga=eo(seg(t,p['start']-0.3,p['start']))*(1-eo(seg(t,nxt-0.2,nxt+0.05)))
            if ga>0:
                ph_=len(lines)*lh+40; rrect(x,60,y0-lh/2-20,W-120,ph_,40,(1,1,1),0.06*ga); rrect(x,60,y0-lh/2-20,W-120,ph_,40,(1,1,1),0.22*ga,fill=False,lw=2)
        out=seg(t,nxt-0.38,nxt+0.02)
        for li,ln in enumerate(lines):
            cyl=y0+li*lh
            x.save(); x.new_path(); x.rectangle(0,cyl-(88 if lh>150 else 74),W,(176 if lh>150 else 150)); x.clip()
            xr=W/2+lw[li]/2
            for j,(w,sp) in enumerate(ln):
                ex=40 if w['key'] else 0; cx=xr-(sp['adv']+ex)/2; xr-=sp['adv']+ex+gap
                k=seg(t,w['start']-0.15,w['start']+0.28)
                if k<=0: continue
                ko=eio(cl(out*1.5-j*0.05-li*0.08))
                dy=lerp(115,0,eo(k))-ko*120
                if w['key']:
                    kp=eo(seg(t,w['start']-0.05,w['start']+0.35)); dyp=lerp(115,0,eo(k))*0.3-ko*120
                    if kp>0:
                        half=sp['adv']/2+20; wpx=2*half*kp
                        if STYLE=='minimal':
                            rrect(x,cx+half-wpx,cyl+40+dyp,wpx,12,6,GOLD,1)
                            sh=seg(t,w['start']+0.3,w['start']+1.0)
                            if 0<sh<1:
                                x.save(); x.new_path(); x.rectangle(cx-half,cyl+36+dyp,2*half,20); x.clip()
                                sx=lerp(cx+half+40,cx-half-40,sh); g=cairo.LinearGradient(sx-40,0,sx+40,0)
                                g.add_color_stop_rgba(0,1,1,1,0); g.add_color_stop_rgba(0.5,1,1,1,0.95); g.add_color_stop_rgba(1,1,1,1,0)
                                x.set_source(g); x.paint(); x.restore()
                                circle(x,sx,cyl+46+dyp,4,GOLD2,math.sin(sh*math.pi))
                        elif STYLE=='paper':
                            x0=cx+half-wpx; poly(x,[(x0-4,cyl-30+dyp),(x0+wpx+6,cyl-38+dyp),(x0+wpx,cyl+44+dyp),(x0+6,cyl+48+dyp)],(1,0.85,0.3),0.8)
                        elif STYLE=='cinema':
                            radial(x,cx,cyl-6+dyp,half*1.3,GOLD,0.22*kp)
                    blit(x,sp,cx,cyl-6+dy,1,1)
                else:
                    blit(x,sp,cx,cyl-6+dy,1,1)
            x.restore()

# ---------------- chrome: background, logo, progress, waveform ----------------
G={}
def init():
    global P
    P=TL.compute(); rng=np.random.default_rng(11)
    G['pt']=np.c_[rng.uniform(0,W,70),rng.uniform(0,H,70),rng.uniform(1.5,4,70),rng.uniform(0,6.3,70),rng.uniform(10,35,70)]
    w=wave.open(ROOT+'/v23/voice.wav'); a=np.frombuffer(w.readframes(w.getnframes()),np.int16).astype(np.float32)/32768
    sr=16000; nb=24; f=np.zeros((NF,nb)); edges=np.geomspace(90,5000,nb+1); fr=np.fft.rfftfreq(1024,1/sr); win=np.hanning(1024)
    for i in range(NF):
        c=int((i/FPS-OFF)*sr)
        if c<0 or c+1024>len(a): continue
        sp=np.abs(np.fft.rfft(a[c:c+1024]*win)); f[i]=[sp[(fr>=edges[k])&(fr<edges[k+1])].mean() for k in range(nb)]
    f=np.log1p(f*4); f/=np.percentile(f[f>0],98)+1e-6
    for i in range(1,NF): f[i]=np.maximum(f[i],f[i-1]*0.8)
    G['feat']=np.clip(f,0,1.1)
    G['bgc']={'minimal':(0.975,0.962,0.93),'paper':(0.89,0.82,0.68),'cinema':(0.02,0.025,0.06)}.get(STYLE,NAVY1)
    if STYLE=='minimal': G['tex']=grain(G['bgc'],0.05,5)
    elif STYLE=='paper': G['tex']=grain(G['bgc'],0.16,6,lines=True)
    elif STYLE=='cinema':
        s_=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); c_=cairo.Context(s_)
        g_=cairo.RadialGradient(540,650,50,540,800,1350); g_.add_color_stop_rgb(0,0.07,0.09,0.2); g_.add_color_stop_rgb(1,0.0,0.0,0.03); c_.set_source(g_); c_.paint(); G['tex']=s_
        G['bok']=[(rng.uniform(0,W),rng.uniform(0,H),rng.uniform(40,130),GOLD if i%3 else LBLUE,rng.uniform(0,1)) for i in range(26)]
import wave
def grain(col,amt,seed,lines=False):
    r=np.random.default_rng(seed); n=r.normal(0,1,(H//2,W//2)); 
    from PIL import Image as _I
    im=_I.fromarray(np.clip(128+n*40,0,255).astype(np.uint8)).resize((W,H),_I.BILINEAR).filter(ImageFilter.GaussianBlur(1.2))
    g=np.asarray(im,np.float32)/255-0.5
    rgb=np.clip(np.array(col)[None,None,:]*(1+g[...,None]*amt),0,1)
    if lines:
        for yy in range(300,1760,68): rgb[yy:yy+2]=rgb[yy:yy+2]*0.86+np.array([0.45,0.6,0.85])*0.14
        rgb[:,W-120:W-117]=rgb[:,W-120:W-117]*0.6+np.array([0.85,0.35,0.35])*0.4
    a=np.dstack([rgb[...,2],rgb[...,1],rgb[...,0],np.ones((H,W))])*255
    buf=bytearray(a.astype(np.uint8).tobytes()); s=cairo.ImageSurface.create_for_data(buf,cairo.FORMAT_ARGB32,W,H); KEEP.append(buf); return s
def background(x,t):
    if STYLE!='navy':
        x.set_source_surface(G['tex'],0,0); x.paint()
        if STYLE=='minimal':
            radial(x,W*0.2+60*math.sin(t*0.3),500,700,LBLUE,0.06); radial(x,W*0.85,H*0.8+60*math.sin(t*0.4),620,GOLD,0.10)
            for (px,py,s,ph_,v) in G['pt'][:30]:
                yy=(py-v*0.5*t)%H; circle(x,px,yy,s,LBLUE if s>2.8 else GOLD,0.18+0.1*math.sin(t+ph_))
        elif STYLE=='paper':
            radial(x,W*0.5,700,800,(1,0.95,0.8),0.25)
        else:
            for i,(bx,by,br,bc,bp) in enumerate(G['bok']):
                yy=(by-12*t*(0.5+bp))%(H+300)-150; xx=bx+30*math.sin(t*0.3+bp*6)
                radial(x,xx,yy,br,bc,0.10+0.06*math.sin(t*0.8+bp*9))
            for i in range(5):
                ang=math.pi/2+(i-2)*0.24+0.05*math.sin(t*0.4+i)
                poly(x,[(540,-200),(540+2400*math.cos(ang-0.04),-200+2400*math.sin(ang-0.04)),(540+2400*math.cos(ang+0.04),-200+2400*math.sin(ang+0.04))],GOLD2,0.035)
            radial(x,VC[0],VC[1],700,LBLUE,0.16)
            for (px,py,s,ph_,v) in G['pt']:
                yy=(py-v*t)%H; circle(x,px,yy,s*0.8,GOLD2,(0.3+0.3*math.sin(t*1.5+ph_))*0.7)
        return
    _bg_navy(x,t)
def _bg_navy(x,t):
    g=cairo.LinearGradient(0,0,0,H); g.add_color_stop_rgb(0,*NAVY1); g.add_color_stop_rgb(1,*NAVY2); x.set_source(g); x.paint()
    # scene accent glow
    radial(x,VC[0]+80*math.sin(t*0.3),VC[1]-40,620,(0.2,0.35,0.7),0.35)
    radial(x,W*0.85,H*0.85+60*math.sin(t*0.4),520,GOLD,0.06)
    # grid dots
    rgba(WHITE,0.06,x)
    for yy in range(40,H,60):
        for xx in range(30,W,60): x.rectangle(xx-1.5,yy-1.5,3,3)
    x.fill()
    for (px,py,s,ph_,v) in G['pt']:
        yy=(py-v*t)%H; a=0.25+0.25*math.sin(t*1.5+ph_); circle(x,px,yy,s,GOLD if s>2.8 else WHITE,a*0.6)
def logo_frame(x,t):
    k=eo(seg(t,0.2,1.6)); ko=eio(seg(t,OUTRO-0.2,OUTRO+0.4))
    if k<=0: return
    a=1-0.0*ko; m=26; r=64
    # path: start top centre, go left (blue half) ... and right (gold half)
    def half(sg):
        pts=[(540,m)]
        cx0=540+sg*(W/2-m-r)
        pts+= [(cx0,m)]
        pts+= arcp(540+sg*(W/2-m-r),m+r,r,-math.pi/2,-math.pi/2+sg*math.pi/2,12)
        pts+= [(540+sg*(W/2-m),H-m-r)]
        pts+= arcp(540+sg*(W/2-m-r),H-m-r,r,-math.pi/2+sg*math.pi/2+(0 if sg>0 else 0), (math.pi/2) ,12) if sg>0 else arcp(540-(W/2-m-r),H-m-r,r,math.pi,math.pi/2,12)
        pts+= [(540,H-m)]
        return pts
    for sg,col in ((-1,LBLUE),(1,LGOLD)):
        pp=half(sg)
        if STYLE=='cinema': glowline(x,pp,col,0.9,4,k=k)
        else: poly(x,partial(pp,k),col,0.95,fill=False,lw=5,close=False)
        # orbit dots like the logo
        if k>0.3:
            P_=np.asarray(pp,float); d=np.r_[0,np.cumsum(np.hypot(*np.diff(P_,axis=0).T))]
            for j in range(5):
                u=((j+0.5)/5+0.015*t*(1 if sg>0 else -1))%1
                if u>k: continue
                L_=u*d[-1]; i_=min(len(P_)-1,max(1,np.searchsorted(d,L_))); f_=(L_-d[i_-1])/max(d[i_]-d[i_-1],1e-6); q=P_[i_-1]+(P_[i_]-P_[i_-1])*f_
                rr=11 if j%2 else 8
                if STYLE=='cinema': radial(x,q[0],q[1],rr*4,col,0.5)
                circle(x,q[0],q[1],rr,col,1)
    # pixel squares (logo motif) bottom-left
    kp=eo(seg(t,1.0,1.8))
    if kp>0:
        for j,(dx,dy,s_,cb) in enumerate(((0,0,22,1),(30,-26,16,0),(34,8,14,1),(-28,-30,12,0),(58,-8,10,0),(10,32,12,0))):
            rrect(x,92+dx-s_/2,1720+dy-s_/2,s_*kp,s_*kp,2,LBLUE if cb else LGOLD,0.95)
def corner_logo(x,t):
    k=back(seg(t,0.15,0.85)); ko=eio(seg(t,OUTRO-0.1,OUTRO+0.5))
    if k<=0 or ko>=1: return
    lg=logo_surface(138); R=92
    cx=W-40-R; cy=44+R
    x.save(); x.translate(cx,cy); s=max(1e-3,k*(1-ko)); x.scale(s,s)
    circle(x,0,7,R,(0,0,0),0.28)
    circle(x,0,0,R,RAWWHITE,1); circle(x,0,0,R,GOLD,1,fill=False,lw=5)
    x.set_source_surface(lg['s'],-lg['w']/2,-lg['h']/2+2); x.paint(); x.restore()
def hud(x,t):
    a=eo(seg(t,0.4,1.0))*(1-eio(seg(t,OUTRO-0.2,OUTRO+0.3)))
    if a<=0: return
    pr=cl((t-OFF)/TL.VOICE_LEN); cx,cy=110,128
    circle(x,cx,cy,48,WHITE,0.15*a,fill=False,lw=8)
    x.new_path(); x.arc(cx,cy,48,-math.pi/2,-math.pi/2+2*math.pi*pr); x.set_line_width(8); x.set_line_cap(cairo.LINE_CAP_ROUND); rgba(GOLD,a,x); x.stroke()
    si=max([i for i in range(len(TL.SCENES)) if t>=scene_span(i)[0]] or [0])
    n=sprite('٠١٢٣٤٥٦٧٨٩'[si+1],46,(255,255,255),b'Black'); blit(x,n,cx,cy-4,1,a)
    tt=sprite(TL.SCENES[si][0],40,(246,196,72),b'Bold'); blit(x,tt,cx+80+tt['adv']/2,cy-4,1,a*eo(seg(t,scene_span(si)[0],scene_span(si)[0]+0.5)))
    # waveform
    f=G['feat'][min(NF-1,int(t*FPS))]; n=len(f); va=a*eo(seg(t,OFF-0.3,OFF+0.3))
    for k in range(n):
        hh=6+56*f[k]
        for sg in (-1,1):
            xx=W/2+sg*(10+k*16); rrect(x,xx-4,1710-hh/2,8,hh,4,GOLD if k%4==0 else WHITE,va*(0.75-0.45*k/n))
def outro(x,t):
    if t<OUTRO-0.1: return
    lt=t-OUTRO
    # logo badge entrance
    k=back(seg(lt,0.1,0.9),1.4); cx,cy=540,690
    if k>0:
        radial(x,cx,cy,520,GOLD,0.25*cl(lt))
        for i in range(3):
            r=300+i*34; a0=lt*(0.9 if i%2 else -0.7)+i; span=math.pi*(0.6+0.25*i)*eo(seg(lt,0.3+i*0.15,1.3+i*0.15))
            x.new_path(); x.arc(cx,cy,r*k,a0,a0+span); x.set_line_width(6-i*1.5); x.set_line_cap(cairo.LINE_CAP_ROUND); rgba(GOLD if i!=1 else WHITE,0.9,x); x.stroke()
            x.new_path(); x.arc(cx,cy,r*k,a0+math.pi,a0+math.pi+span*0.5); x.stroke()
        circle(x,cx,cy+10,262*k,(0,0,0),0.25); circle(x,cx,cy,262*k,RAWWHITE,1); circle(x,cx,cy,262*k,GOLD,1,fill=False,lw=7)
        lg=logo_surface(400); x.save(); x.translate(cx,cy+6); s=max(1e-3,k*eo(seg(lt,0.1,0.5))); x.scale(s,s); x.set_source_surface(lg['s'],-lg['w']/2,-lg['h']/2); x.paint(); x.restore()
    kt=eo(seg(lt,1.1,1.6))
    if kt>0:
        sp=sprite("تابعونا على",64,(246,196,72),b'Bold'); blit(x,sp,540,1085+(1-kt)*30,1,kt)
        glowline(x,[(540-260*kt,1140),(540+260*kt,1140)],GOLD,kt*0.6,3)
    kk=seg(lt,1.45,2.25)
    if kk>0:
        e=back(kk,1.4); a=eo(kk*1.5)
        x.save(); x.translate(540,1290); x.scale(max(1e-3,lerp(0.6,1,e)),max(1e-3,lerp(0.6,1,e)))
        social_row(x,0,0,a,r=50,fs=62,pill=True,t=t,lt=lt)
        x.restore()
def social_icon(x,kind,cx,cy,r,a):
    if kind=='ig':
        g=cairo.LinearGradient(cx-r,cy+r,cx+r,cy-r); g.add_color_stop_rgb(0,0.99,0.69,0.27); g.add_color_stop_rgb(0.5,0.88,0.19,0.42); g.add_color_stop_rgb(1,0.51,0.23,0.71)
        x.save(); x.new_path(); x.arc(cx,cy,r,0,2*math.pi); x.clip(); x.set_source(g); x.paint_with_alpha(a); x.restore()
        ic=0xf16d
    else:
        circle(x,cx,cy,r,(0,0,0),a); circle(x,cx,cy,r,WHITE,a*0.9,fill=False,lw=max(1.5,r*0.06)); ic=0xe61b
    isp=sprite(chr(ic),max(12,int(r*1.12)),(255,255,255),kind='fa',rtl=False); blit(x,isp,cx,cy,1,a)
def social_row(x,cx,cy,a,r,fs,pill=False,t=0,lt=0,col=(14,32,80)):
    hs=sprite(HANDLE,fs,col,b'Bold',rtl=False); gap=r*0.35; sp=r*0.7
    total=4*r+gap+sp+hs['adv']; x0=cx-total/2
    if pill:
        pw=total+2*r*1.1; ph=2*r+36
        rrect(x,cx-pw/2,cy-ph/2+8,pw,ph,ph/2,(0,0,0),0.25*a); rrect(x,cx-pw/2,cy-ph/2,pw,ph,ph/2,RAWWHITE,a)
        sw=seg(lt,2.7,3.5)
        if 0<sw<1:
            x.save(); x.new_path(); x.rectangle(cx-pw/2,cy-ph/2,pw,ph); x.clip(); sx=lerp(cx-pw/2-100,cx+pw/2+100,sw)
            g=cairo.LinearGradient(sx-90,0,sx+90,0); g.add_color_stop_rgba(0,1,0.9,0.6,0); g.add_color_stop_rgba(0.5,1,0.85,0.4,0.45); g.add_color_stop_rgba(1,1,0.9,0.6,0)
            x.set_source(g); x.paint(); x.restore()
    # handle on the left, icons on the right (X then Instagram)
    blit(x,hs,x0+hs['adv']/2,cy-fs*0.06,1,a)
    ix=x0+hs['adv']+sp+r
    social_icon(x,'x',ix,cy,r,a); social_icon(x,'ig',ix+2*r+gap,cy,r,a)
def footer(x,t):
    a=eo(seg(t,0.6,1.3))*(1-eio(seg(t,OUTRO-0.2,OUTRO+0.3)))
    if a<=0: return
    rrect(x,540-250,1838-38,500,76,38,WHITE,0.08*a)
    social_row(x,540,1838,a*0.95,r=22,fs=34,col=(255,255,255))

TRANS=['iris','wipe','push','tiles']
def scene_pat(x,si,t,sc=1.0,dx=0.0):
    x.push_group(); x.save(); x.translate(VC[0]+dx,VC[1]); x.scale(sc,sc); SCENE_FN[si](x,t); x.restore(); return x.pop_group()
def draw_scenes(x,t):
    N=len(SCENE_FN)
    for i in range(1,N):
        B=scene_span(i)[0]+0.3; t0,t1=B-0.35,B+0.45
        if t0<=t<=t1:
            p=(t-t0)/(t1-t0); e=eio(p); kind=TRANS[(i-1)%len(TRANS)]
            pA=scene_pat(x,i-1,t,lerp(1,1.08,e) if kind!='push' else 1, -W*e if kind=='push' else 0)
            pB=scene_pat(x,i,t,lerp(0.92,1,e) if kind!='push' else 1, W*(1-e) if kind=='push' else 0)
            if kind=='iris':
                R=lerp(0,1500,eo(p)); cx,cy=VC
                x.save(); x.new_path(); x.rectangle(0,0,W,H); x.arc_negative(cx,cy,max(R,0.1),0,-2*math.pi); x.set_fill_rule(cairo.FILL_RULE_EVEN_ODD); x.clip(); x.set_source(pA); x.paint(); x.restore()
                x.save(); x.new_path(); x.arc(cx,cy,max(R,0.1),0,2*math.pi); x.clip(); x.set_source(pB); x.paint(); x.restore()
                if 0<p<1:
                    radial(x,cx,cy,R+60,GOLD,0.0)
                    circle(x,cx,cy,R,GOLD,0.9*(1-p*0.6),fill=False,lw=14*(1-p)+3); circle(x,cx,cy,R*0.86,WHITE,0.35*(1-p),fill=False,lw=3)
            elif kind=='wipe':
                f=lerp(-500,W+H*0.45+500,e)   # band moves right->left along x'=(W-x)+0.45y
                def region(lo,hi):
                    x.new_path()
                    pts=[]
                    for (yy) in (0,H):
                        pts.append((W-(lo-0.45*yy),yy))
                    pts2=[(W-(hi-0.45*yy),yy) for yy in (H,0)]
                    q=pts+pts2; x.move_to(*q[0])
                    for pt in q[1:]: x.line_to(*pt)
                    x.close_path()
                x.save(); region(f,99999); x.clip(); x.set_source(pA); x.paint(); x.restore()
                x.save(); region(-99999,f); x.clip(); x.set_source(pB); x.paint(); x.restore()
                if 0<p<1:
                    for wdt,al in ((120,0.18),(60,0.35),(18,0.95)):
                        x.save(); region(f-wdt/2,f+wdt/2); rgba(GOLD if wdt>18 else GOLD2,al,x); x.fill(); x.restore()
                    x.save(); region(f-wdt-4,f-wdt+2); rgba(WHITE,0.7,x); x.fill(); x.restore()
            elif kind=='push':
                x.set_source(pA); x.paint(); x.set_source(pB); x.paint()
                if 0.05<p<0.95:
                    k=math.sin(p*math.pi)
                    for j in range(9):
                        yy=260+j*95+20*math.sin(j*3.1); ln=lerp(120,420,(j%3)/2)*k; xx=lerp(W+200,-400,e)+((j*137)%300)
                        rrect(x,xx,yy,ln,6,3,GOLD if j%2 else WHITE,0.55*k)
            else:  # tiles
                cs=108; cols=int(W/cs)+1; rows=int(H/cs)+1; cx,cy=VC; dmax=math.hypot(W,H)*0.6
                flipped=[]; tiles=[]
                for r in range(rows):
                    for c in range(cols):
                        tx,ty=c*cs,r*cs; d=math.hypot(tx+cs/2-cx,ty+cs/2-cy)/dmax
                        tp=cl(p*1.7-d*0.7); tiles.append((tx,ty,tp,(r+c)%3))
                        if tp>=0.5: flipped.append((tx,ty))
                x.set_source(pA); x.paint()
                if flipped:
                    x.save(); x.new_path()
                    for (tx,ty) in flipped: x.rectangle(tx,ty,cs+0.5,cs+0.5)
                    x.clip(); x.set_source(pB); x.paint(); x.restore()
                for (tx,ty,tp,k) in tiles:
                    sz=math.sin(tp*math.pi)*cs*0.92
                    if sz>1: rrect(x,tx+cs/2-sz/2,ty+cs/2-sz/2,sz,sz,sz*0.18,[GOLD,(0.16,0.3,0.62),GOLD2][k],0.95)
            return
    # single scene (no boundary transition)
    for si in range(N):
        a,b=scene_span(si)
        if si==0:
            if t>scene_span(1)[0]+0.3 if N>1 else False: continue
            zin=eo(seg(t,a-0.1,a+0.55)); s=lerp(0.85,1,zin); al=zin
        elif si==N-1:
            if t<a+0.3: continue
            zout=eio(seg(t,b-0.15,b+0.45)); s=lerp(1,1.35,zout); al=1-zout
        else:
            if not (a+0.3<=t<=scene_span(si+1)[0]+0.3): continue
            s=1; al=1
        if si==0 and N>1 and t>scene_span(1)[0]+0.3: continue
        if al<=0: continue
        pat=scene_pat(x,si,t,s); x.set_source(pat); x.paint_with_alpha(al)
def transition_ring(x,t):
    k=seg(t,OUTRO-0.3,OUTRO+0.5)
    if 0<k<1: circle(x,540,690,60+1100*eo(k),GOLD,0.6*(1-k),fill=False,lw=12*(1-k)+2)
def frame(fi):
    t=fi/FPS; FT[0]=t
    surf=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); x=cairo.Context(surf); x.set_antialias(cairo.ANTIALIAS_BEST)
    background(x,t)
    # intro sweep lines
    ki=seg(t,0,1.1)
    if 0<ki<1:
        for k in range(3): glowline(x,[(lerp(-200,1300,eo(cl(ki*1.3-k*0.12))),620+k*40),(lerp(-400,1100,eo(cl(ki*1.3-k*0.12))),620+k*40)],GOLD,1-ki,4)
    draw_scenes(x,t)
    transition_ring(x,t); OVERLAY(x,t)
    logo_frame(x,t); kinetic(x,t); hud(x,t); footer(x,t); corner_logo(x,t); outro(x,t)
    fade=eo(seg(t,0,0.35))*(1-eio(seg(t,DUR-0.6,DUR)))
    if fade<1: fc=G['bgc']; x.set_source_rgba(fc[0],fc[1],fc[2],1-fade); x.paint()
    surf.flush(); a=np.ndarray((H,W,4),np.uint8,surf.get_data())
    return a[...,[2,1,0]].tobytes()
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
    p.stdin.close(); p.wait(); print('done')
