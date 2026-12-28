# Reel v27: Muse in WhatsApp — full-bleed story style (framed night opener, coloured scenes, bold transitions, single closing scene)
import sys,os,math,subprocess,numpy as np,cairo
HERE=os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0,HERE+'/../v26code'); sys.path.insert(0,HERE+'/../v27code')
import reel26 as N
from reel26 import (R,B,W,H,FPS,cl,seg,eo,eio,back,lerp,circle,rrect,poly,radial,sprite,blit,mi,pop_ring,LBLUE,LGOLD,GOLD,
                    S_,G,sparkles,NAVY,BLUEC,text_line,top_logo,bottom_handle,init,sky,IV,GL)
from render import (fluffy,hidden_list,wa_phone,wa_wall,wa_header,wa_input,wa_bubble,ticks,hand,ripple,result,CMDS,ring,ban,
                    icon_disc,WA_TXT,WA_GRAY)
CMDS=[('ر',0xe145)]
from PIL import Image
from render import rgba
from multiprocessing import Pool
TEMPO=1.04; OFF=1.4; VOICE_LEN=95.15
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.6; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B,N): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=740
CXC=600
L=[(0, 8.72), (9.28, 19.84), (20.4, 31.04), (31.6, 38.88), (39.44, 53.32), (53.6, 65.68), (66.0, 76.32), (76.44, 85.68), (85.76, 90.32), (90.52, 99.04)]
def ls(i): return T(L[i][0])
def le(i): return T(L[i][1])
SC=[0,T(9.0),T(20.15),T(31.35),T(39.2),T(53.45),T(65.8),T(76.3),T(90.35)]
KINDS=[None,'burst','diag','push','zoom','diag','push','zoom','doors']
PAL={1:((0.03,0.42,0.46),(0.05,0.62,0.6)),2:((0.22,0.10,0.42),(0.42,0.18,0.55)),3:((0.86,0.36,0.34),(0.98,0.58,0.42)),
     4:((0.10,0.32,0.78),(0.30,0.62,0.98)),5:((0.06,0.48,0.30),(0.20,0.70,0.45)),6:((0.92,0.48,0.10),(1.0,0.70,0.30)),7:((0.45,0.10,0.32),(0.72,0.22,0.42))}
def colorbg(x,i,t):
    N.BGS[i]=PAL[i]; N.colorbg(x,i,t)
def tl(x,words,y,t0,t,**k): text_line(x,words,y,t0-0.08,t,cx=k.pop('cx',CXC),**k)
def side_cmds(x,t):
    s0,s1=SIDE
    a=eo(seg(t,SC[s0]-0.3,SC[s0]+0.3))*(1-eio(seg(t,SC[s1]+0.1,SC[s1]+0.6)))
    if a<=0: return
    n=len(CMDS); ys=[520+i*(800/(n-1)) for i in range(n)]
    poly(x,[(112,ys[0]),(112,ys[-1])],(1,0.9,0.6,1),0.35*a,fill=False,lw=3,close=False)
    for i,y in enumerate(ys):
        on=t>=SC[s0+i]; k=seg(t,SC[s0+i],SC[s0+i]+0.6)
        r=lerp(30,40,eo(k)) if on else 28
        circle(x,112,y,r,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,mi(CMDS[i][1],int(r*1.1),(14,32,80) if on else (60,70,110)),112,y,1,a)
        if on: pop_ring(x,112,y,56,k,a)
SIDE=(1,6)
# ---------- scenes ----------
NV=(14,32,80); INKF=(0.06,0.13,0.31,1)
AD=str.maketrans('0123456789','٠١٢٣٤٥٦٧٨٩')
def ar(v): return str(v).translate(AD)
def panel(x,y0,h,a=1,w=760,cx=None):
    cx=CXC if cx is None else cx
    rrect(x,cx-w/2+6,y0+10,w,h,40,(0,0,0,1),0.15*a); rrect(x,cx-w/2,y0,w,h,40,(1,1,1,1),0.97*a)
def step_badge(x,i,t,t0):
    kn=back(seg(t,t0-0.1,t0+0.35))
    if kn>0:
        x.save(); x.translate(CXC-300,330); x.scale(S_(kn),S_(kn)); circle(x,0,0,62,LGOLD,1); blit(x,sprite("١٢٣٤٥٦"[i],70,NAVY,b'Black'),0,-4,1,1); x.restore()
def chip(x,cx,cy,txt,k,bg=(1,1,1,1),fg=(14,32,80),size=36,ic=None):
    if k<=0: return
    sp=sprite(txt,size,fg,b'Black'); w=sp['adv']+(110 if ic else 70); h=size*2.1
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k)); rrect(x,-w/2,-h/2,w,h,h/2,bg,1)
    if ic: blit(x,mi(ic,int(size*1.1),fg),w/2-40,0,1,1); blit(x,sp,-20,-3,1,1)
    else: blit(x,sp,0,-3,1,1)
    x.restore()
def bubble_q(x,t,t0,l1,l2,w1,w2,key):
    kq=back(seg(t,t0-0.1,t0+0.4),1.3)
    if kq>0:
        x.save(); x.translate(540,1240); x.scale(S_(kq),S_(kq))
        rrect(x,-430,-110,860,220,50,(1,1,1,1),0.96); poly(x,[(-220,106),(-260,170),(-150,106)],(1,1,1,1),0.96); x.restore()
        tl(x,l1,1190,w1,t,size=68,col=NAVY,key=key,keycol=BLUEC,cx=540)
        tl(x,l2,1290,w2,t,size=68,col=NAVY,cx=540)
# ---------- realistic spreadsheet tutorial ----------
XG=(0.13,0.45,0.27,1); XGL=(0.85,0.93,0.87,1); GRID=(0.85,0.86,0.88,1); HDR=(0.95,0.95,0.96,1)
WX,WY,WW,WH=60,400,960,780; CW=176; RH=54; R0=160
NAMES=["ريم","هند","سلمى","جود","لين","مريم","نوف","شهد"]
SCO=[[92,88,85],[64,58,49],[45,40,38],[95,90,93],[71,66,52],[38,52,41],[80,77,70],[60,55,62]]
GROUP=[]
for s in SCO:
    m=sum(s)/3; GROUP.append("متقدّمة" if m>=75 else ("متوسطة" if m>=55 else "تحتاج دعمًا"))
SKN=["الفهم","التطبيق","التحليل"]
WEAK=[SKN[int(np.argmin(s))] for s in SCO]
GC={"متقدّمة":(30,140,90),"متوسطة":(16,90,190),"تحتاج دعمًا":(210,100,20)}
def colx(widths,i):
    r=WX+WW-50-sum(widths[:i]); return r-widths[i], r
def cellc(widths,i,row):
    a,b=colx(widths,i); return (a+b)/2, WY+R0+(row-0.5)*RH
import re as _re
def mixed(x,s,right,y,size,col=(30,30,30),maxw=None):
    toks=[tk for tk in _re.split(r'([\u0600-\u06FF]+)',s) if tk]
    sps=[sprite(tk,size,col,b'Regular',rtl=bool(_re.match(r'[\u0600-\u06FF]',tk))) for tk in toks]
    tot=sum(sp['adv'] for sp in sps); sc=min(1,maxw/tot) if maxw and tot>0 else 1
    px=right-tot*sc
    for sp in sps: blit(x,sp,px+sp['adv']*sc/2,y,sc,1); px+=sp['adv']*sc
def draw_window(x,t,title,cols,sel=None,sel_ants=0,formula="",namebox="",tabs=(),hl_cols={},cell_fx=None):
    # cols: list of (header, values[8], width_factor, color)
    widths=[CW*c[2] for c in cols]
    rrect(x,WX,WY,WW,WH,14,(1,1,1,1),1)
    # title bar + ribbon
    rrect(x,WX,WY,WW,44,14,XG,1); x.rectangle(WX,WY+24,WW,20); rgba(XG,1,x); x.fill()
    blit(x,sprite(title,24,(255,255,254),b'Bold'),WX+WW/2,WY+21,1,1)
    for j,c in enumerate(((1,0.37,0.34),(1,0.75,0.2),(0.3,0.8,0.35))): circle(x,WX+26+j*24,WY+22,7,c+(1,),1)
    x.rectangle(WX,WY+44,WW,40); rgba((0.97,0.97,0.97,1),1,x); x.fill()
    for j,lab in enumerate(["الصفحة الرئيسية","إدراج","الصيغ","البيانات"]):
        sp=sprite(lab,18,(60,60,60),b'Regular'); blit(x,sp,WX+WW-70-j*130,WY+64,1,1)
    # formula bar
    x.rectangle(WX,WY+84,WW,44); rgba((1,1,1,1),1,x); x.fill()
    rrect(x,WX+WW-120,WY+92,108,28,4,(1,1,1,1),1); rrect(x,WX+WW-120,WY+92,108,28,4,GRID,1,fill=False,lw=1.5)
    blit(x,sprite(namebox,18,(40,40,40),b'Regular',rtl=False),WX+WW-66,WY+106,1,1)
    blit(x,sprite("fx",20,(100,100,100),b'Bold',rtl=False),WX+WW-148,WY+106,1,1)
    if formula:
        if formula.startswith("="): mixed(x,formula,WX+WW-175,WY+106,20)
        else:
            fs=sprite(formula,20,(30,30,30),b'Regular'); blit(x,fs,WX+WW-175-fs['adv']/2,WY+106,1,1)
    poly(x,[(WX,WY+128),(WX+WW,WY+128)],GRID,1,fill=False,lw=1.5,close=False)
    # headers
    x.rectangle(WX,WY+128,WW,32); rgba(HDR,1,x); x.fill()
    x.rectangle(WX+WW-50,WY+128,50,R0-128+9*RH); rgba(HDR,1,x); x.fill()
    for r in range(1,10):
        y=WY+R0+(r-0.5)*RH; blit(x,sprite(str(r),18,(90,90,90),b'Regular',rtl=False),WX+WW-25,y,1,1)
        poly(x,[(WX,WY+R0+r*RH),(WX+WW,WY+R0+r*RH)],GRID,1,fill=False,lw=1,close=False)
    L="ABCDEF"
    for i,(h,vals,wf,colr) in enumerate(cols):
        a,b=colx(widths,i)
        if b-a<2: continue
        if i in hl_cols:
            c,al=hl_cols[i]; x.rectangle(a,WY+R0,b-a,9*RH); rgba(c,al,x); x.fill()
        blit(x,sprite(L[i],18,(90,90,90),b'Regular',rtl=False),(a+b)/2,WY+144,min(1,wf*1.2),1)
        poly(x,[(a,WY+128),(a,WY+R0+9*RH)],GRID,1,fill=False,lw=1,close=False)
        if wf>0.5:
            x.save(); x.rectangle(a,WY+R0,b-a,9*RH); x.clip()
            if h: blit(x,sprite(h,22,(20,20,20),b'Bold'),(a+b)/2,WY+R0+RH/2,1,1)
            for r,v in enumerate(vals):
                if v is None: continue
                vv,va=(v if isinstance(v,tuple) else (v,1))
                cc=colr
                if isinstance(colr,dict): cc=colr.get(vv,(20,20,20))
                if va>0: blit(x,sprite(str(vv),22,cc,b'Bold' if colr!=(20,20,20) else b'Regular',rtl=not str(vv).isdigit()),(a+b)/2,WY+R0+(r+1.5)*RH,1,va)
            x.restore()
    # selection
    if sel:
        c0,c1,r0,r1=sel; a,_=colx(widths,c1); _,b=colx(widths,c0)
        y0=WY+R0+(r0-1)*RH; y1=WY+R0+r1*RH
        x.rectangle(a,y0,b-a,y1-y0); rgba((0.13,0.45,0.27,1),0.10,x); x.fill()
        if sel_ants>0:
            x.save(); x.set_dash([10,8],t*40); x.rectangle(a,y0,b-a,y1-y0); x.set_line_width(3); rgba(XG,1,x); x.stroke(); x.restore()
        else:
            x.rectangle(a,y0,b-a,y1-y0); x.set_line_width(3); rgba(XG,1,x); x.stroke()
            x.rectangle(a-6,y1-6,12,12); rgba(XG,1,x); x.fill(); x.rectangle(a-6,y1-6,12,12); rgba((1,1,1,1),1,x); x.set_line_width(2); x.stroke()
    if cell_fx:
        (ci,r),txt=cell_fx; cx,cy=cellc(widths,ci,r); a,b=colx(widths,ci)
        x.rectangle(a,cy-RH/2,b-a,RH); rgba((1,1,1,1),1,x); x.fill(); x.rectangle(a,cy-RH/2,b-a,RH); x.set_line_width(3); rgba(XG,1,x); x.stroke()
        mixed(x,txt,b-6,cy,17,maxw=b-a-12)
    # tabs
    x.rectangle(WX,WY+WH-50,WW,50); rgba((0.95,0.95,0.95,1),1,x); x.fill()
    px=WX+WW-30
    for nm,act,gold,al in tabs:
        if al<=0: continue
        sp=sprite(nm,20,(20,20,20) if act else (90,90,90),b'Bold' if act else b'Regular'); w=sp['adv']+40
        if act: rrect(x,px-w,WY+WH-50,w,40,6,(1,1,1,1),al); x.rectangle(px-w,WY+WH-14,w,4); rgba(XG,al,x); x.fill()
        if gold: rrect(x,px-w,WY+WH-50,w,40,6,(1,0.88,0.55,1),al)
        blit(x,sp,px-w/2,WY+WH-30,1,al); px-=w+6
    circle(x,px-22,WY+WH-30,13,(0.85,0.85,0.85,1),1); blit(x,sprite("+",22,(80,80,80),b'Bold',rtl=False),px-22,WY+WH-31,1,1)
    rrect(x,WX,WY,WW,WH,14,(0.75,0.77,0.8,1),1,fill=False,lw=2)
    return widths
def plus_tab_pos(tabs):
    px=WX+WW-30
    for nm,act,gold,al in tabs:
        if al<=0: continue
        px-=sprite(nm,20,(0,0,0),b'Regular')['adv']+46
    return px-22,WY+WH-30
def tab_pos(tabs,k):
    px=WX+WW-30
    for i,(nm,act,gold,al) in enumerate(tabs):
        w=sprite(nm,20,(0,0,0),b'Regular')['adv']+40
        if i==k: return px-w/2,WY+WH-30
        px-=w+6
def cursor(x,px,py,a=1,click=0):
    if a<=0: return
    if 0<click<1: circle(x,px,py,10+30*eo(click),(0.95,0.75,0.2,1),(1-click)*a,fill=False,lw=5)
    x.save(); x.translate(px,py); x.scale(1.5,1.5)
    pts=[(0,0),(0,26),(7,20),(12,31),(16,29),(11,18),(20,18)]
    poly(x,[(p[0]+1.5,p[1]+1.5) for p in pts],(0,0,0,1),0.3*a); poly(x,pts,(1,1,1,1),a); poly(x,pts,(0,0,0,1),a,fill=False,lw=1.6)
    x.restore()
def path(t,keys):
    # keys: list of (time,x,y); linear eased between
    if t<=keys[0][0]: return keys[0][1],keys[0][2]
    for (t0,x0,y0),(t1,x1,y1) in zip(keys,keys[1:]):
        if t<=t1: e=eio(seg(t,t0,t1)); return lerp(x0,x1,e),lerp(y0,y1,e)
    return keys[-1][1],keys[-1][2]
def clicks(t,times):
    for c in times:
        if c<=t<c+0.45: return (t-c)/0.45
    return 0
def menu(x,px,py,items,hov,a=1):
    if a<=0: return
    w=220; h=len(items)*44+12
    x.save(); x.translate(px,py); x.scale(lerp(0.9,1,a),lerp(0.9,1,a))
    rrect(x,-w+4,6,w,h,8,(0,0,0,1),0.18*a); rrect(x,-w,0,w,h,8,(1,1,1,1),a); rrect(x,-w,0,w,h,8,GRID,a,fill=False,lw=1.5)
    for i,it in enumerate(items):
        if i==hov: rrect(x,-w+6,6+i*44,w-12,40,6,XGL,a)
        blit(x,sprite(it,20,(30,30,30),b'Bold' if i==hov else b'Regular'),-w/2,28+i*44,1,a)
    x.restore()
def keycaps(x,cx,cy,keys,k):
    if k<=0: return
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k))
    ws=[sprite(kk,34,(30,30,30),b'Black',rtl=False)['adv']+44 for kk in keys]; tot=sum(ws)+40*(len(keys)-1); px=-tot/2
    for kk,w in zip(keys,ws):
        rrect(x,px,-34,w,72,14,(0.2,0.2,0.25,1),0.9); rrect(x,px,-40,w,72,14,(1,1,1,1),1); rrect(x,px,-40,w,72,14,(0.7,0.7,0.75,1),1,fill=False,lw=2)
        blit(x,sprite(kk,34,(30,30,30),b'Black',rtl=False),px+w/2,-6,1,1); px+=w
        if kk!=keys[-1]: blit(x,sprite("+",34,(255,255,254),b'Black',rtl=False),px+20,-6,1,1); px+=40
    x.restore()
CAM=[0]
def screen(x,t,draw_fn,cam):
    # device bezel, clipped window, camera (fx,fy,s)
    rrect(x,40,378,1000,826,34,(0.08,0.09,0.12,1),1); rrect(x,40,378,1000,826,34,(1,1,1,1),0.15,fill=False,lw=2)
    fx,fy,s=cam
    if s>1.001:
        hw=484/s; hh=397/s; fx=min(max(fx,WX+hw),WX+WW-hw); fy=min(max(fy,WY+hh),WY+WH-hh)
    x.save(); rrect_path=N.rr_path if hasattr(N,'rr_path') else None
    x.new_path(); x.rectangle(56,394,968,794); x.clip()
    x.translate(540,791); x.scale(s,s); x.translate(-fx,-fy)
    draw_fn(x); x.restore()
def camf(t,keys):
    if t<=keys[0][0]: return keys[0][1:]
    for k0,k1 in zip(keys,keys[1:]):
        if t<=k1[0]:
            e=eio(seg(t,k0[0],k1[0])); return tuple(lerp(a,b,e) for a,b in zip(k0[1:],k1[1:]))
    return keys[-1][1:]
FULL=(540,791,1.0)
def V(w): return T(w)
def base_cols():
    return [("الاسم",NAMES,1,(20,20,20)),("الفهم",[str(s[0]) for s in SCO],1,(20,20,20)),("التطبيق",[str(s[1]) for s in SCO],1,(20,20,20)),("التحليل",[str(s[2]) for s in SCO],1,(20,20,20))]
# ---------- progress ----------
STEPN=["رموز","مفتاح","حذف","تحليل","إعادة"]
STEPT=[9.28,20.4,31.6,39.44,66.0]
def progress(x,t):
    a=eo(seg(t,SC[1]-0.2,SC[1]+0.4))*(1-eio(seg(t,SC[8]-0.1,SC[8]+0.4)))
    if a<=0: return
    poly(x,[(200,325),(880,325)],(1,1,1,1),0.3*a,fill=False,lw=4,close=False)
    for i,nm in enumerate(STEPN):
        cx=880-i*170; st=V(STEPT[i]); on=t>=st; k=seg(t,st,st+0.5)
        circle(x,cx,325,26 if on else 22,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,sprite(ar(i+1),26,NAVY,b'Black'),cx,322,1,a)
        if on: pop_ring(x,cx,325,40,k,a)
        blit(x,sprite(nm,20,(255,255,254),b'Bold'),cx,362,1,a*(1 if on else 0.6))
def side_cmds(x,t): progress(x,t)
def codes(): return ["طالبة %d"%(i+1) for i in range(8)]
# ---------- scenes ----------
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.5,1.4))
    if k>0:
        x.save(); x.translate(540,700); x.scale(S_(k),S_(k)); radial(x,0,0,360,GOLD,0.25)
        rrect(x,-250,-190,500,380,22,(1,1,1,1),0.97); rrect(x,-250,-190,500,40,22,XG,1); x.rectangle(-250,-165,500,15); rgba(XG,1,x); x.fill()
        for r in range(6):
            for c in range(3): rrect(x,90-c*150,-120+r*50,120,30,6,(0.9,0.92,0.95,1) if r else XGL,1)
        kb=eio(seg(t,V(3.6),V(4.9)))
        for r in range(1,6): rrect(x,90,-120+r*50,120,30,6,(0.3,0.33,0.4,1),kb)
        ks=back(seg(t,V(4.4),V(5.1)))
        if ks>0: x.save(); x.translate(200,150); x.scale(S_(ks),S_(ks)); circle(x,0,0,90,LGOLD,1); blit(x,mi(0xe897,100,NAVY),0,0,1,1); x.restore()
        x.restore()
    tl(x,["حلّل","نتائج","طلابك","بالذكاء","الاصطناعي…"],1150,0,t,size=70,col=IV,key="بالذكاء",keycol=GL,cx=540)
    tl(x,["دون","أن","تكشف","اسمًا","واحدًا"],1280,V(3.6),t,size=88,col=GL,key="اسمًا",keycol=IV,cx=540)
    tl(x,["خطوة","بخطوة"],1400,V(6.48),t,size=70,col=IV,cx=540)
def s1(x,t):
    colorbg(x,1,t)
    ins=eio(seg(t,V(11.6),V(12.1))); hdrB=V(12.3); c2=V(14.0); drag0,drag1=V(16.1),V(17.7)
    mx,my=WX+WW-50-CW*1.5,WY+144
    def draw(x):
        cols=base_cols(); vals=[None]*8
        if t>=c2: vals[0]=("طالبة 1",cl((t-c2)/0.4))
        n=int(cl((t-drag0)/(drag1-drag0))*7.999) if t>drag0 else 0
        for i in range(1,n+1): vals[i]="طالبة %d"%(i+1)
        hd="الرمز"[:int(cl((t-hdrB)/0.6)*5)] if t>hdrB else ""
        cols.insert(1,(hd,vals,ins,(16,60,170)))
        sel=None
        if V(12.1)<t<V(13.6): sel=(1,1,1,1)
        elif V(13.6)<=t<drag0: sel=(1,1,2,2)
        elif t>=drag0: sel=(1,1,2,2+n)
        widths=draw_window(x,t,"كشف الدرجات",cols,sel=sel,formula=("الرمز" if V(12.1)<t<V(13.6) and hd else ("طالبة 1" if c2<=t<drag0 else "")),
            namebox=("B1" if V(12.1)<t<V(13.6) else ("B2" if t>=V(13.6) else "A1")),tabs=[("الدرجات",True,False,1)])
        ma=eo(seg(t,V(10.4),V(10.6)))*(1-seg(t,V(11.6),V(11.8)))
        menu(x,mx+10,my+10,["قص","نسخ","لصق","إدراج","حذف"],3 if t>V(11.1) else -1,ma)
        a2,b2=colx(widths,1); fhx,fhy=a2,WY+R0+2*RH
        keys=[(V(9.3),700,900),(V(10.2),mx,my),(V(10.9),mx-110,my+10+3*44+30),(V(11.5),mx-110,my+160),(V(12.0),mx,WY+R0+RH/2),(V(13.5),mx,WY+R0+RH*1.5),(V(15.6),fhx,fhy),(drag0,fhx,fhy),(drag1,fhx,WY+R0+9*RH),(V(19.5),fhx-40,WY+R0+9*RH+30)]
        px,py=path(t,keys); cursor(x,px,py,1,clicks(t,[V(10.3),V(11.55),V(12.05),V(13.55),drag0]))
    cam=camf(t,[(V(9.3),*FULL),(V(9.9),800,640,1.35),(V(15.4),800,700,1.35),(V(16.0),760,820,1.25),(V(18.6),760,820,1.25),(V(19.6),*FULL)])
    screen(x,t,draw,cam)
    tl(x,["الخطوة","١:","أدرج","عمود","«الرمز»"],1290,V(9.28),t,size=70,col=IV,key="«الرمز»",keycol=GL)
    tl(x,["اكتب","«طالبة","1»","ثم","اسحب","مقبض","التعبئة"],1400,V(13.12),t,size=56,col=IV,key="اسحب",keycol=GL)
def s2(x,t):
    colorbg(x,2,t)
    newtab=V(24.5); paste=V(25.0); ren=V(26.2)
    def draw(x):
        if t<newtab:
            cols=base_cols(); cols.insert(1,("الرمز",codes(),1,(16,60,170)))
            sel=None
            if t>V(22.2):
                sc=cl((t-V(22.2))/1.2); sel=(0,1 if sc>0.5 else 0,1,1+int(sc*8))
            draw_window(x,t,"كشف الدرجات",cols,sel=sel,sel_ants=1 if t>V(24.0) else 0,namebox="A1",tabs=[("الدرجات",True,False,1)])
            px,py=path(t,[(V(20.4),700,900),(V(22.0),WX+WW-50-CW*0.5,WY+R0+RH/2),(V(23.5),WX+WW-50-CW*1.5,WY+R0+9*RH-RH/2),(V(24.3),*plus_tab_pos([("الدرجات",True,False,1)]))])
            cursor(x,px,py,1,clicks(t,[V(22.1),V(24.35)]))
        else:
            nm="المفتاح"[:int(cl((t-ren)/0.7)*7)] if t>ren else "ورقة2"
            if V(25.7)<t<ren: nm=""
            tabs=[("الدرجات",False,False,1),(nm if nm else " ",True,t>ren+0.8,1)]
            pasted=t>paste; E=("",[None]*8,1,(0,0,0))
            cols=[("الاسم",NAMES,1,(20,20,20)),("الرمز",codes(),1,(16,60,170)),E,E] if pasted else [E,E,E,E]
            draw_window(x,t,"كشف الدرجات",cols,sel=(0,1,1,9) if pasted else (0,0,1,1),namebox="A1",tabs=tabs)
            tp=tab_pos(tabs,1); px,py=path(t,[(newtab,*plus_tab_pos([("الدرجات",True,False,1)])),(V(25.4),tp[0],tp[1]),(V(29),tp[0]+30,tp[1]-90)])
            cursor(x,px,py,1,clicks(t,[V(25.55),V(25.7)]))
            if t>ren+0.8:
                kl=back(seg(t,ren+0.8,ren+1.2)); x.save(); x.translate(tp[0]+60,tp[1]); x.scale(S_(kl),S_(kl)); blit(x,mi(0xe0da,26,(150,100,10)),0,0,1,1); x.restore()
    cam=camf(t,[(V(20.4),*FULL),(V(24.6),*FULL),(V(25.3),760,1000,1.4),(V(27.9),760,1000,1.4),(V(28.5),*FULL)])
    screen(x,t,draw,cam)
    keycaps(x,540,1240,["Ctrl","C"],back(seg(t,V(23.9),V(24.2)))*(1-seg(t,V(24.5),V(24.8))))
    keycaps(x,540,1240,["Ctrl","V"],back(seg(t,V(24.9),V(25.2)))*(1-seg(t,V(25.6),V(25.9))))
    kb=back(seg(t,V(28.3),V(28.8)))
    if kb>0:
        x.save(); x.translate(540,790); x.scale(S_(kb),S_(kb)); radial(x,0,0,300,GOLD,0.5); circle(x,0,0,120,LGOLD,1); blit(x,mi(0xe897,130,NAVY),0,0,1,1); x.restore()
        chip(x,540,960,"لا تخرج من جهازك",kb,bg=(1,1,1,1),fg=(180,40,40),size=34,ic=0xe31e)
    tl(x,["الخطوة","٢:","انسخ","الاسم","والرمز"],1290,V(20.4),t,size=68,col=IV,key="٢:",keycol=GL)
    tl(x,["إلى","ورقة","جديدة","«المفتاح»"],1400,V(24.32),t,size=62,col=IV,key="«المفتاح»",keycol=GL)
def s3(x,t):
    colorbg(x,3,t)
    ren=V(33.6); dele=V(35.5)
    def draw(x):
        gone=eio(seg(t,dele,dele+0.6))
        cols=base_cols(); cols.insert(1,("الرمز",codes(),1,(16,60,170)))
        cols[0]=(cols[0][0],cols[0][1],1-gone,cols[0][3])
        nm="للتحليل"[:int(cl((t-ren)/0.6)*7)] if t>ren else ("الدرجات (2)" if t>V(33.0) else "")
        tabs=[("الدرجات",t<V(33.0),False,1),("المفتاح",False,True,1)]
        if t>V(33.0): tabs.append((nm if nm else " ",True,False,1))
        hl={0:((0.95,0.3,0.3,1),0.25*eo(seg(t,V(34.6),V(34.9)))*(1-gone))}
        draw_window(x,t,"كشف الدرجات",cols,sel=(0,0,1,9) if V(34.6)<t<dele else None,namebox="A1",tabs=tabs,hl_cols=hl)
        tp0=tab_pos(tabs,0); mxh,myh=WX+WW-50-CW*0.5,WY+144
        m1=eo(seg(t,V(32.2),V(32.4)))*(1-seg(t,V(32.9),V(33.1)))
        menu(x,tp0[0]+100,tp0[1]-250,["إدراج…","حذف","إعادة تسمية","نقل أو نسخ…"],3 if t>V(32.6) else -1,m1)
        m2=eo(seg(t,V(34.9),V(35.05)))*(1-seg(t,dele,dele+0.2))
        menu(x,mxh+10,myh+10,["قص","نسخ","لصق","إدراج","حذف"],4 if t>V(35.25) else -1,m2)
        tpn=tab_pos(tabs,len(tabs)-1)
        px,py=path(t,[(V(31.6),700,900),(V(32.1),*tp0),(V(32.6),tp0[0]-60,tp0[1]-80),(V(33.2),*tpn),(V(34.5),mxh,myh),(V(35.2),mxh-110,myh+10+4*44+30),(V(37.5),700,1000)])
        cursor(x,px,py,1,clicks(t,[V(32.15),V(32.85),V(33.4),V(34.6),dele-0.1]))
    cam=camf(t,[(V(31.6),*FULL),(V(32.0),700,1000,1.35),(V(33.9),700,1000,1.35),(V(34.5),780,700,1.3),(V(36.4),780,700,1.3),(V(37.0),*FULL)])
    screen(x,t,draw,cam)
    kb=back(seg(t,V(36.64),V(37.0)))
    chip(x,540,1240,"لا أسماء… رمز ودرجات فقط",kb,bg=(0.15,0.62,0.42,1),fg=(255,255,254),size=34,ic=0xe86c)
    tl(x,["الخطوة","٣:","في","نسخة","التحليل"],1330,V(31.6),t,size=68,col=IV,key="٣:",keycol=GL)
    tl(x,["احذف","عمود","الأسماء"],1440,V(34.92),t,size=62,col=IV,key="الأسماء",keycol=(14,32,80))
# ---- step 4: analysis types ----
TYPES=[("تحليل المفردات",0xe8ef,47.04),("تحليل الاختبار",0xe85d,48.64),("تحليل المستويات",0xe8e5,50.24),("نسب الإتقان",0xe86c,52.08)]
QP=[88,72,45,63,30]
LV=[sum(1 for g in GROUP if g==k) for k in ("متقدّمة","متوسطة","تحتاج دعمًا")]
MAS=[round(100*sum(1 for s in SCO if s[j]>=70)/8) for j in range(3)]
def ai_frame(x):
    rrect(x,WX,WY,WW,WH,14,(0.98,0.98,1,1),1)
    rrect(x,WX,WY,WW,56,14,(0.93,0.93,0.98,1),1); x.rectangle(WX,WY+30,WW,26); rgba((0.93,0.93,0.98,1),1,x); x.fill()
    blit(x,mi(0xe65f,30,(110,80,230)),WX+WW-36,WY+28,1,1); sp=sprite("مساعد الذكاء الاصطناعي",24,(40,40,60),b'Bold'); blit(x,sp,WX+WW-64-sp['adv']/2,WY+28,1,1)
def preview(x,i,cx,cy,a):
    if a<=0: return
    W,H=820,250
    rrect(x,cx-W/2,cy-H/2,W,H,18,(1,1,1,1),a); rrect(x,cx-W/2,cy-H/2,W,H,18,GRID,a,fill=False,lw=1.5)
    if i==0:
        for j,p in enumerate(QP):
            bx=cx+300-j*150; h=150*p/100; c=(0.15,0.62,0.42,1) if p>=70 else ((0.95,0.6,0.15,1) if p>=50 else (0.9,0.3,0.3,1))
            rrect(x,bx-35,cy+85-h,70,h,8,c,a); blit(x,sprite(ar(p)+"٪",20,(30,30,30),b'Bold'),bx,cy+70-h,1,a); blit(x,sprite("س"+ar(j+1),20,(60,60,80),b'Bold'),bx,cy+105,1,a)
    elif i==1:
        for j,(lab,v) in enumerate((("المتوسط","٦٧"),("الأعلى","٩٥"),("الأدنى","٣٨"),("النجاح","٨٨٪"))):
            bx=cx+300-j*200; rrect(x,bx-85,cy-80,170,160,16,(0.93,0.95,1,1),a)
            blit(x,sprite(v,52,(16,60,170),b'Black'),bx,cy-10,1,a); blit(x,sprite(lab,22,(60,60,80),b'Bold'),bx,cy+50,1,a)
    elif i==2:
        cols=[(0.15,0.62,0.42,1),(0.13,0.4,0.8,1),(0.9,0.5,0.15,1)]; labs=["متقدّمة","متوسطة","تحتاج دعمًا"]; px=cx+360
        for j in range(3):
            w=720*LV[j]/8; rrect(x,px-w,cy-60,w-6,70,10,cols[j],a); blit(x,sprite(ar(LV[j]),34,(255,255,254),b'Black'),px-w/2,cy-25,1,a)
            blit(x,sprite(labs[j],22,(40,40,60),b'Bold'),px-w/2,cy+45,1,a); px-=w
    else:
        for j,p in enumerate(MAS):
            bx=cx+250-j*250
            x.new_path(); x.arc(bx,cy-10,70,0,6.2832); x.set_line_width(22); rgba((0.9,0.9,0.94,1),a,x); x.stroke()
            x.new_path(); x.arc(bx,cy-10,70,-1.5708,-1.5708+6.2832*p/100); rgba((0.43,0.31,0.9,1),a,x); x.stroke()
            blit(x,sprite(ar(p)+"٪",32,(40,30,90),b'Black'),bx,cy-12,1,a); blit(x,sprite(SKN[j],22,(60,60,80),b'Bold'),bx,cy+95,1,a)
def cur_type(t):
    c=-1
    for j,(_,_,w) in enumerate(TYPES):
        if t>=V(w)-0.1: c=j
    return c
def s4(x,t):
    colorbg(x,4,t)
    paste=V(41.6); opts=V(44.4)
    def draw(x):
        ai_frame(x); y=WY+74
        if t>paste:
            k=eo(seg(t,paste,paste+0.4)); h=9*24+20
            rrect(x,WX+WW-560,y,530,h,20,(0.86,0.9,1,1),k)
            for r in range(-1,8):
                yy=y+20+(r+1)*24; row=["الرمز","الفهم","التطبيق","التحليل"] if r<0 else ["طالبة %d"%(r+1)]+[str(v) for v in SCO[r]]
                for c,v in enumerate(row): blit(x,sprite(v,16,(30,30,60),b'Bold' if r<0 else b'Regular',rtl=not v.isdigit()),WX+WW-100-c*125,yy,1,k)
        cur=cur_type(t)
        for j,(nm,ic,w) in enumerate(TYPES):
            kk=back(seg(t,opts+0.12*j,opts+0.12*j+0.4))
            if kk<=0: continue
            cx=WX+WW-140-(j%2)*0+0; cx=WX+WW/2+200-(j%2)*400; cy=WY+330+(j//2)*62
            on=j==cur
            x.save(); x.translate(cx,cy); x.scale(S_(kk)*(1.05 if on else 1),S_(kk)*(1.05 if on else 1))
            rrect(x,-180,-26,360,52,26,(0.43,0.31,0.9,1) if on else (1,1,1,1),1); rrect(x,-180,-26,360,52,26,(0.43,0.31,0.9,1),1,fill=False,lw=2)
            col=(255,255,254) if on else (70,50,160)
            blit(x,mi(ic,26,col),140,0,1,1); blit(x,sprite(nm,22,col,b'Bold'),-10,0,1,1); x.restore()
        for j in range(4):
            st=V(TYPES[j][2])-0.1; en=V(TYPES[j+1][2])-0.1 if j<3 else 1e9
            a=eo(seg(t,st,st+0.35))*(1-eo(seg(t,en,en+0.25)))
            preview(x,j,WX+WW/2,WY+585,a)
        rrect(x,WX+30,WY+WH-80,WW-60,58,29,(1,1,1,1),1); rrect(x,WX+30,WY+WH-80,WW-60,58,29,GRID,1,fill=False,lw=2)
        blit(x,sprite("اكتب رسالتك…",20,(150,150,150),b'Regular'),WX+WW-150,WY+WH-51,1,1)
        circle(x,WX+70,WY+WH-51,20,(0.43,0.31,0.9,1),1); blit(x,mi(0xe163,20,(255,255,254)),WX+70,WY+WH-51,1,1)
        keys=[(V(39.5),700,1000),(V(41.2),700,WY+WH-51),(V(43.8),700,WY+WH-51)]
        for j,(_,_,w) in enumerate(TYPES): keys.append((V(w)-0.15,WX+WW/2+200-(j%2)*400+60,WY+330+(j//2)*62+10))
        px,py=path(t,keys); cursor(x,px,py,1,clicks(t,[V(41.4)]+[V(w)-0.12 for _,_,w in TYPES]))
    cam=camf(t,[(V(39.44),*FULL),(V(46.8),*FULL)])
    screen(x,t,draw,cam)
    keycaps(x,540,1240,["Ctrl","V"],back(seg(t,paste-0.2,paste+0.1))*(1-seg(t,paste+0.6,paste+0.9)))
    tl(x,["الخطوة","٤:","الصق","الجدول","في","أداة","الذكاء","الاصطناعي"],1300,V(39.44),t,size=56,col=IV,key="٤:",keycol=GL)
    tl(x,["واختر","نوع","التحليل"],1400,V(44.32),t,size=64,col=IV,key="نوع",keycol=GL,out=eio(seg(t,V(46.8),V(47.0))))
    cur=cur_type(t)
    if cur>=0:
        kk=back(seg(t,V(TYPES[cur][2])-0.1,V(TYPES[cur][2])+0.25))
        chip(x,540,1420,TYPES[cur][0],kk,bg=LGOLD,fg=NAVY,size=46,ic=TYPES[cur][1])
# ---- step 4b: output form ----
FORMS=[("لوحة مؤشرات تفاعلية",55.64),("عرض تقديمي",58.08),("ملف إكسل جاهز",59.8)]
def mock(x,i):
    rrect(x,-140,-170,280,340,22,(1,1,1,1),1)
    if i==0:
        rrect(x,-140,-170,280,40,22,(0.12,0.16,0.3,1),1); x.rectangle(-140,-145,280,15); rgba((0.12,0.16,0.3,1),1,x); x.fill()
        for j,c in enumerate(((0.15,0.62,0.42,1),(0.13,0.4,0.8,1),(0.9,0.5,0.15,1))): rrect(x,40-j*90,-110,80,55,10,c,1)
        for j,h in enumerate((90,60,120,40,75)): rrect(x,95-j*45,110-h,30,h,6,(0.43,0.31,0.9,1),1)
        x.new_path(); x.arc(-80,-10,38,0,6.28); x.set_line_width(16); rgba((0.9,0.9,0.94,1),1,x); x.stroke()
        x.new_path(); x.arc(-80,-10,38,-1.57,2.8); rgba((0.15,0.62,0.42,1),1,x); x.stroke()
        blit(x,mi(0xe871,36,(255,255,254)),95,-152,1,1)
    elif i==1:
        for j in (2,1):
            rrect(x,-120+j*12,-120-j*12,240,170,12,(0.85,0.87,0.95,1),1)
        rrect(x,-120,-120,240,170,12,(1,1,1,1),1); rrect(x,-120,-120,240,170,12,GRID,1,fill=False,lw=2)
        rrect(x,-120,-120,240,36,12,(0.85,0.3,0.25,1),1); x.rectangle(-120,-100,240,16); rgba((0.85,0.3,0.25,1),1,x); x.fill()
        for j,h in enumerate((60,90,45)): rrect(x,-90+j*40,40-h,26,h,5,(0.13,0.4,0.8,1),1)
        for j in range(3): rrect(x,10,-60+j*28,90,10,5,(0.7,0.72,0.8,1),1)
        blit(x,mi(0xe41b,60,(217,77,64)),0,110,1,1)
    else:
        rrect(x,-140,-170,280,40,22,XG,1); x.rectangle(-140,-145,280,15); rgba(XG,1,x); x.fill()
        for r in range(6):
            for c in range(3): rrect(x,40-c*90,-110+r*36,80,26,5,(0.9,0.93,0.9,1) if r else XGL,1)
        rrect(x,-60,95,120,50,12,XG,1); blit(x,sprite("xlsx",28,(255,255,254),b'Black',rtl=False),0,119,1,1)
def s5(x,t):
    colorbg(x,5,t)
    imp=V(61.6); dim=eio(seg(t,imp-0.2,imp+0.4))
    for i,(lab,w) in enumerate(FORMS):
        k=back(seg(t,V(w)-0.15,V(w)+0.4))
        if k<=0: continue
        on=V(w)-0.15<=t<(V(FORMS[i+1][1])-0.15 if i<2 else imp)
        cx=820-i*280; cy=lerp(660,560,dim); sc=S_(k)*(1.08 if on else 1)*lerp(1,0.72,dim)
        x.save(); x.translate(cx,cy); x.scale(sc,sc)
        if on: radial(x,0,0,260,GOLD,0.45)
        mock(x,i); x.restore()
        blit(x,sprite(lab,30,(255,255,254),b'Black'),cx,lerp(890,720,dim),S_(k)*min(1,250/sprite(lab,30,(255,255,254),b'Black')['adv'])*lerp(1,0.85,dim),1)
    k2=back(seg(t,imp,imp+0.5))
    if k2>0:
        x.save(); x.translate(540,960); x.scale(S_(k2),S_(k2))
        rrect(x,-420,-170,840,340,24,(1,1,1,1),1)
        hdr=["الرمز","المجموعة","المهارة الأضعف"]
        for c,h in enumerate(hdr):
            cx=270-c*270
            if c==0: rrect(x,cx-120,-150,240,300,16,(1,0.88,0.5,1),0.6+0.4*abs(np.sin(t*4)))
            blit(x,sprite(h,26,(14,32,80),b'Black'),cx,-115,1,1)
            for r in range(4):
                v=["طالبة %d"%(r+1),GROUP[r],WEAK[r]][c]
                blit(x,sprite(v,24,GC.get(v,(40,40,60)) if c==1 else ((16,60,170) if c==0 else (40,40,60)),b'Bold'),cx,-60+r*52,1,1)
        x.restore()
        kp=back(seg(t,V(62.64),V(63.1)))
        if kp>0: x.save(); x.translate(810,770); x.scale(S_(kp),S_(kp)); circle(x,0,0,46,(0.85,0.2,0.25,1),1); blit(x,mi(0xe55f,52,(255,255,254)),0,0,1,1); x.restore()
    tl(x,["ثم","اختر","شكل","النتيجة"],1300,V(53.6),t,size=72,col=IV,key="شكل",keycol=GL,out=eio(seg(t,imp-0.3,imp)))
    if t>imp-0.1:
        tl(x,["المهم:","اطلب","أن","يبقى","عمود","«الرمز»"],1300,imp,t,size=62,col=IV,key="«الرمز»",keycol=GL)
        tl(x,["في","النتيجة"],1410,V(64.72),t,size=62,col=IV)
# ---- step 5 method 1 ----
def s6(x,t):
    colorbg(x,6,t)
    hd=V(67.68); f0=V(70.8); enter=V(75.7)
    FX=[(V(70.8),"=XLOOKUP("),(V(73.44),"=XLOOKUP(A2,"),(V(74.0),"=XLOOKUP(A2,المفتاح!B:B,"),(V(74.92),"=XLOOKUP(A2,المفتاح!B:B,المفتاح!A:A)")]
    def ftext():
        s=""
        for i,(tt,ss) in enumerate(FX):
            if t>=tt:
                prev=FX[i-1][1] if i else ""; q=cl((t-tt)/0.5); s=prev+ss[len(prev):len(prev)+int((len(ss)-len(prev))*q)]
        return s
    def draw(x):
        names=[None]*8
        if t>enter: names[0]=(NAMES[0],1)
        for i in range(1,8):
            tt=enter+0.4+0.08*i
            if t>tt: names[i]=(NAMES[i],cl((t-tt)/0.25))
        hdr="الاسم"[:int(cl((t-hd)/0.5)*5)] if t>hd else ""
        cols=[("الرمز",codes(),1,(16,60,170)),("المجموعة",GROUP,1,GC),("المهارة الأضعف",WEAK,1,(20,20,20)),(hdr,names,1,(20,20,20))]
        ft=ftext() if f0<=t<enter else ""
        hl={3:((1,0.88,0.4,1),0.35*eo(seg(t,enter+1.2,enter+1.6)))} if t>enter+1.2 else {}
        sel=None
        if hd-0.3<t<f0: sel=(3,3,1,1)
        elif t>=enter+0.3: sel=(3,3,2,2+int(cl((t-enter-0.3)/0.8)*7))
        widths=draw_window(x,t,"كشف الدرجات",cols,sel=sel if not (f0<=t<enter) else None,formula=ft,namebox="D2" if t>=f0 else "D1",
            tabs=[("الدرجات",False,False,1),("المفتاح",False,True,1),("للتحليل",False,False,1),("النتيجة",True,False,1)],hl_cols=hl,
            cell_fx=((3,2),ft) if f0<=t<enter and ft else None)
        if V(73.44)<t<enter:
            cx,cy=cellc(widths,0,2); a,b=colx(widths,0); x.save(); x.set_dash([8,6],t*30); x.rectangle(a+3,cy-RH/2+3,b-a-6,RH-6); x.set_line_width(3); rgba((0.2,0.45,0.95,1),1,x); x.stroke(); x.restore()
        a3,b3=colx(widths,3); fhx,fhy=a3,WY+R0+2*RH
        px,py=path(t,[(V(66),700,900),(hd-0.4,(a3+b3)/2,WY+R0+RH/2),(f0-0.4,(a3+b3)/2,WY+R0+RH*1.5),(enter+0.1,(a3+b3)/2,WY+R0+RH*1.5+40),(enter+0.3,fhx,fhy),(V(77),fhx-60,fhy+80)])
        cursor(x,px,py,1,clicks(t,[hd-0.35,f0-0.35,enter+0.3]))
    cam=camf(t,[(V(66),*FULL),(V(70.4),*FULL),(V(71.0),560,560,1.45),(V(75.4),560,560,1.45),(V(76.0),*FULL)])
    screen(x,t,draw,cam)
    for j,(w,lab) in enumerate(((73.44,"١ يبحث عن الرمز"),(74.0,"٢ في ورقة «المفتاح»"),(74.92,"٣ ويجلب الاسم"))):
        kk=back(seg(t,V(w),V(w)+0.35))
        chip(x,540,1385+j*72,lab,kk,bg=[(0.2,0.45,0.95,1),(0.85,0.3,0.6,1),(0.55,0.35,0.9,1)][j],fg=(255,255,254),size=30)
    keycaps(x,540,1240,["Enter"],back(seg(t,enter-0.2,enter+0.1))*(1-seg(t,enter+0.5,enter+0.8)))
    if t<V(69.0): tl(x,["الخطوة","٥:","أعد","الأسماء"],1300,V(66.0),t,size=72,col=IV,key="٥:",keycol=GL,out=eio(seg(t,V(68.8),V(69.1))))
    else: tl(x,["الطريقة","١:","دالة","XLOOKUP"],1300,V(69.12),t,size=66,col=IV,key="XLOOKUP",keycol=GL)
# ---- method 2: sort + copy ----
ORD=[0,3,6,1,4,7,2,5]   # AI output order (by group)
def table(x,x0,y0,w,title,hdrs,rows,colw,a=1,hl=None,tcol=XG):
    rrect(x,x0,y0,w,70+9*50,14,(1,1,1,1),a); rrect(x,x0,y0,w,46,14,tcol,a); x.rectangle(x0,y0+26,w,20); rgba(tcol,a,x); x.fill()
    blit(x,sprite(title,24,(255,255,254),b'Black'),x0+w/2,y0+23,1,a)
    px=x0+w
    for c,h in enumerate(hdrs):
        cw=colw[c]
        if hl and c in hl: x.rectangle(px-cw,y0+50,cw,9*50+10); rgba(hl[c][0],hl[c][1],x); x.fill()
        blit(x,sprite(h,22,(14,32,80),b'Black'),px-cw/2,y0+76,1,a); px-=cw
    for r in range(1,10): poly(x,[(x0,y0+50+r*50+10),(x0+w,y0+50+r*50+10)],GRID,a,fill=False,lw=1,close=False)
    for (v,col,c,yy,al) in rows:
        px=x0+w-sum(colw[:c])-colw[c]/2
        if al>0: blit(x,sprite(v,21,col,b'Bold'),px,yy,1,a*al)
    rrect(x,x0,y0,w,70+9*50,14,(0.75,0.77,0.8,1),a,fill=False,lw=2)
def s7(x,t):
    colorbg(x,7,t)
    srt=V(79.6); srt2=V(80.5); cp=V(82.0); ps=V(83.5); ret=V(85.76)
    LX,RX,Y0=80,600,470
    def draw(x):
        rrect(x,WX,WY,WW,WH,14,(0.95,0.96,0.97,1),1)
        # sort buttons
        for bx,tt in ((LX+230,srt),(RX+190,srt2)):
            on=t>tt; rrect(x,bx-90,WY+14,180,46,23,XGL if on else (1,1,1,1),1); rrect(x,bx-90,WY+14,180,46,23,XG,1,fill=False,lw=2)
            blit(x,mi(0xe164,26,(30,110,60)),bx+60,WY+37,1,1); blit(x,sprite("فرز تصاعدي",20,(30,90,50),b'Bold'),bx-15,WY+37,1,1)
        # left: result
        q=eio(seg(t,srt,srt+0.9)); rows=[]
        for pos,i in enumerate(ORD):
            yy=lerp(Y0+110+pos*50,Y0+110+i*50,q)
            rows+= [("طالبة %d"%(i+1),(16,60,170),0,yy,1),(GROUP[i],GC[GROUP[i]],1,yy,1)]
            tt=ps+0.6+0.07*i
            if t>tt: rows.append((NAMES[i],(20,20,20),2,yy,cl((t-tt)/0.2)))
        hl={2:((1,0.88,0.4,1),0.45*eo(seg(t,ret-0.4,ret)))} if t>ret-0.4 else None
        table(x,LX,Y0,460,"النتيجة",["الرمز","المجموعة","الاسم"],rows,[150,170,140],hl=hl,tcol=(0.43,0.31,0.9,1))
        rrows=[]
        for i in range(8):
            yy=Y0+110+i*50; rrows+=[(NAMES[i],(20,20,20),0,yy,1),("طالبة %d"%(i+1),(16,60,170),1,yy,1)]
        table(x,RX,Y0,400,"المفتاح",["الاسم","الرمز"],rrows,[200,200])
        if cp-0.3<t<ps+1.2:
            x.save(); x.set_dash([10,8],t*40); x.rectangle(RX+200,Y0+50,200,9*50+10); x.set_line_width(4); rgba(XG,1,x); x.stroke(); x.restore()
        # flying names
        for i in range(8):
            k=seg(t,ps+0.07*i,ps+0.6+0.07*i)
            if 0<k<1:
                e=eio(k); fx=lerp(RX+300,LX+70,e); fy=Y0+110+i*50-60*np.sin(np.pi*e)
                rrect(x,fx-50,fy-18,100,36,10,(1,0.88,0.5,1),0.9); blit(x,sprite(NAMES[i],21,(20,20,20),b'Bold'),fx,fy,1,1)
        px,py=path(t,[(V(76.5),540,900),(srt-0.4,LX+290,WY+37),(srt2-0.3,RX+250,WY+37),(cp-0.4,RX+300,Y0+76),(cp,RX+300,Y0+76+400),(ps-0.3,LX+70,Y0+110),(V(87),LX+120,Y0+560)])
        cursor(x,px,py,1,clicks(t,[srt-0.2,srt2-0.15,cp-0.35,ps-0.2]))
    cam=camf(t,[(V(76.4),*FULL),(V(85.5),*FULL),(V(86.3),330,820,1.45),(V(99),330,820,1.45)])
    screen(x,t,draw,cam)
    keycaps(x,540,1240,["Ctrl","C"],back(seg(t,cp-0.1,cp+0.2))*(1-seg(t,cp+0.7,cp+1.0)))
    keycaps(x,540,1240,["Ctrl","V"],back(seg(t,ps-0.2,ps+0.1))*(1-seg(t,ps+0.6,ps+0.9)))
    if t<ret-0.1:
        tl(x,["الطريقة","٢:","بلا","دوال"],1300,V(76.44),t,size=72,col=IV,key="بلا",keycol=GL,out=eio(seg(t,ret-0.4,ret-0.1)))
        tl(x,["رتّب","حسب","الرمز","•","انسخ","•","الصق"],1410,V(79.24),t,size=58,col=IV,key="رتّب",keycol=GL,out=eio(seg(t,ret-0.4,ret-0.1)))
    else:
        tl(x,["ها","هي","الأسماء","عادت!"],1300,ret,t,size=84,col=IV,key="عادت!",keycol=GL)
        tl(x,["كل","طالبة","أمام","نتيجتها"],1420,V(87.72),t,size=62,col=IV)
def s8(x,t):
    sky(x,t,warm=0.3); t0=V(90.52); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,720,300,k,t,12)
    kb=back(seg(t,t0-0.2,t0+0.5))
    if kb>0:
        x.save(); x.translate(540,720); x.scale(S_(kb),S_(kb)); radial(x,0,0,380,GOLD,0.4); circle(x,0,0,170,LGOLD,1); blit(x,mi(0xe897,180,NAVY),0,0,1,1); x.restore()
        kc=back(seg(t,V(91.76)-0.1,V(91.76)+0.4))
        if kc>0: x.save(); x.translate(680,600); x.scale(S_(kc),S_(kc)); circle(x,0,0,60,(0.15,0.68,0.45,1),1); blit(x,mi(0xe5ca,72,(255,255,254)),0,0,1,1); x.restore()
    qa=V(93.9); out=eio(seg(t,qa-0.3,qa))
    tl(x,["تحليل","دقيق…"],1180,t0,t,size=96,col=GL,out=out,cx=540)
    tl(x,["وخصوصية","محفوظة"],1300,V(91.76),t,size=84,col=IV,out=out,cx=540)
    if t>qa-0.2: bubble_q(x,t,qa,["أي","نوع","تحليل"],["تحتاجه","أكثر؟"],V(96.28),V(97.5),"تحليل")
DINGS=[(9.28,1568),(11.55,1319),(14.0,1397),(17.7,1760),(20.4,1568),(24.2,1175),(25.0,1319),(28.3,1760),(31.6,1568),(35.5,1047),(36.64,1760),(39.44,1568),(41.6,1319),(47.04,1175),(48.64,1319),(50.24,1397),(52.08,1568),(55.64,1175),(58.08,1319),(59.8,1397),(61.6,1760),(66.0,1568),(75.7,1319),(76.3,1760),(79.6,1175),(83.5,1319),(85.76,1976),(91.76,1760),(96.28,1976)]

SCENES=[s0,s1,s2,s3,s4,s5,s6,s7,s8]
TR=0.75
def draw(x,t):
    si=sum(1 for b in SC[1:] if t>=b); b=SC[si] if si>0 else -9
    if not(si>0 and t<b+TR):
        SCENES[si](x,t); return
    e=(t-b)/TR; E=eio(e); kind=KINDS[si]
    x.push_group(); SCENES[si-1](x,t); A=x.pop_group(); x.push_group(); SCENES[si](x,t); Bp=x.pop_group()
    if kind=='burst':
        cx,cy=540,720; Rr=lerp(0,2300,E); x.set_source(A); x.paint()
        x.save(); x.new_path(); x.arc(cx,cy,max(Rr,0.1),0,2*math.pi); x.clip(); x.set_source(Bp); x.paint(); x.restore()
        circle(x,cx,cy,Rr,(1,0.85,0.45,1),1-E,fill=False,lw=24)
    elif kind=='diag':
        x.set_source(A); x.paint(); d=lerp(-700,W+H,E); sg=1 if si%2 else -1
        x.save()
        if sg<0: x.translate(W,0); x.scale(-1,1)
        x.new_path(); x.move_to(d,0); x.line_to(d-H*0.6,H); x.line_to(-H,H); x.line_to(-H,0); x.close_path(); x.clip()
        if sg<0: x.scale(-1,1); x.translate(-W,0)
        x.set_source(Bp); x.paint(); x.restore()
        x.save()
        if sg<0: x.translate(W,0); x.scale(-1,1)
        poly(x,[(d,0),(d+70,0),(d+70-H*0.6,H),(d-H*0.6,H)],(1,0.82,0.3,1),1); x.restore()
    elif kind=='push':
        x.save(); x.translate(0,-H*E); x.set_source(A); x.paint(); x.restore()
        x.save(); x.translate(0,H*(1-E)); x.set_source(Bp); x.paint(); x.restore()
        if 0<E<1: rrect(x,0,H*(1-E)-14,W,28,0,(1,0.85,0.4,1),1)
    elif kind=='zoom':
        x.save(); x.translate(540,960); s=lerp(1,2.4,E); x.scale(s,s); x.translate(-540,-960); x.set_source(A); x.paint(); x.restore()
        x.save(); x.translate(540,960); s=lerp(1.35,1,eo(e)); x.scale(s,s); x.translate(-540,-960); x.set_source(Bp); x.paint_with_alpha(eo(e)); x.restore()
    else:
        x.set_source(Bp); x.paint()
        for sg in (-1,1):
            x.save(); x.new_path(); x.rectangle(0 if sg<0 else W/2,0,W/2,H); x.clip(); x.translate(sg*W/2*E,0); x.set_source(A); x.paint(); x.restore()
        for sg in (-1,1): poly(x,[(W/2+sg*W/2*E,0),(W/2+sg*W/2*E,H)],(1,0.85,0.4,1),1-E,fill=False,lw=16,close=False)
def frame(fi):
    t=fi/FPS; R.FT[0]=t
    surf=cairo.ImageSurface(cairo.FORMAT_ARGB32,W,H); x=cairo.Context(surf); x.set_antialias(cairo.ANTIALIAS_BEST)
    fin=eio(seg(t,OUTRO-0.4,OUTRO+0.2))
    if fin<1:
        x.push_group(); draw(x,t); side_cmds(x,t); x.pop_group_to_source(); x.paint()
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
    with Pool(3,initializer=init,maxtasksperchild=60) as pool:
        for b in pool.imap(frame,range(NF),chunksize=4): p.stdin.write(b)
    p.stdin.close(); p.wait()
