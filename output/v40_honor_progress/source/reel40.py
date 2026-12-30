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
TEMPO=1.04; OFF=1.4; VOICE_LEN=67.31
def T(w): return OFF+w/TEMPO
VEND=OFF+VOICE_LEN; OUTRO=VEND+1.6; DUR=OUTRO+4.4; NF=int(DUR*FPS)
for m in (R,B,N): m.OFF=OFF; m.VEND=VEND; m.OUTRO=OUTRO; m.DUR=DUR
B.MAXW=740
CXC=600
L=[(0, 14.0), (14.04, 25.6), (26.08, 41.36), (41.4, 52.56), (52.68, 66.56), (66.68, 75.52), (75.64, 83.12), (83.24, 89.28), (89.52, 100.4)]
def ls(i): return T(L[i][0])
def le(i): return T(L[i][1])
SC=[0,T(9.15),T(18.15),T(27.22),T(38.88),T(50.04),T(59.18),T(63.96)]
KINDS=[None,'burst','diag','push','zoom','diag','push','doors']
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
T_CLS= [('الصف الخامس', 'خامس 1', 29), ('الصف الخامس', 'خامس 2', 26), ('الصف الخامس', 'خامس 3', 30), ('الصف الخامس', 'خامس 4', 24), ('الصف الخامس', 'خامس 5', 25), ('الصف الخامس', 'خامس 6', 25), ('الصف السادس', 'سادس 1', 29), ('الصف السادس', 'سادس 2', 24), ('الصف السادس', 'سادس 3', 27), ('الصف السادس', 'سادس 4', 24), ('الصف السادس', 'سادس 5', 25), ('الصف السادس', 'سادس 6', 30)]
T_SUBJ= ['التربية الإسلامية', 'اللغة العربية', 'الرياضيات', 'العلوم', 'الدراسات الاجتماعية', 'اللغة الإنجليزية']
T_ASSIGN= [['معلمة 1', 'معلمة 1', 'معلمة 1'], ['معلمة 3', 'معلمة 3', 'معلمة 3'], ['معلمة 5', 'معلمة 5', 'معلمة 5'], ['معلمة 7', 'معلمة 7', 'معلمة 7'], ['معلمة 9', 'معلمة 9', 'معلمة 9'], ['معلمة 11', 'معلمة 11', 'معلمة 11']]
T_IN= [[17, 13, 20], [20, 11, 18], [20, 19, 19], [15, 17, 17], [12, 18, 24], [12, 20, 16]]
T_PCT= [[0.586206896551724, 0.5, 0.59748427672956], [0.689655172413793, 0.423076923076923, 0.610062893081761], [0.689655172413793, 0.730769230769231, 0.650943396226415], [0.517241379310345, 0.653846153846154, 0.628930817610063], [0.413793103448276, 0.692307692307692, 0.622641509433962], [0.413793103448276, 0.769230769230769, 0.669811320754717]]
T_CMP= [('التربية الإسلامية', 0.59748427672956, 0.60062893081761, 0.00314465408805031), ('اللغة العربية', 0.610062893081761, 0.625786163522013, 0.0157232704402516), ('الرياضيات', 0.650943396226415, 0.682389937106918, 0.0314465408805031), ('العلوم', 0.628930817610063, 0.660377358490566, 0.0314465408805031), ('الدراسات الاجتماعية', 0.622641509433962, 0.650943396226415, 0.0283018867924528), ('اللغة الإنجليزية', 0.669811320754717, 0.638364779874214, -0.0314465408805031), ('جميع المواد', 0.629979035639413, 0.643081761006289, 0.0131027253668763)]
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
STEPN=["الفرق","الفئات","الإكسل","التكريم"]
STEPT=[18.2,27.28,38.96,50.08]
def progress(x,t):
    a=eo(seg(t,SC[2]-0.2,SC[2]+0.4))*(1-eio(seg(t,SC[6]-0.1,SC[6]+0.4)))
    if a<=0: return
    poly(x,[(230,325),(830,325)],(1,1,1,1),0.3*a,fill=False,lw=4,close=False)
    for i,nm in enumerate(STEPN):
        cx=830-i*200; st=V(STEPT[i]); on=t>=st; k=seg(t,st,st+0.5)
        circle(x,cx,325,25 if on else 21,LGOLD if on else (1,1,1,1),a*(1 if on else 0.35))
        blit(x,sprite(ar(i+1),24,NAVY,b'Black'),cx,322,1,a)
        if on: pop_ring(x,cx,325,38,k,a)
        blit(x,sprite(nm,20,(255,255,254),b'Bold'),cx,362,1,a*(1 if on else 0.6))
def side_cmds(x,t): progress(x,t)
def caption_seq(x,t,y,items,size=58):
    for i,(w,words,key) in enumerate(items):
        nxt=V(items[i+1][0]) if i+1<len(items) else 1e9
        if V(w)-0.15<=t<nxt:
            tl(x,words,y,V(w),t,size=size,col=IV,key=key,keycol=GL,out=eio(seg(t,nxt-0.3,nxt)) if nxt<1e8 else 0)
def card(x,x0,y0,w,h,a=1,r=30,col=(1,1,1,1)):
    if a<=0: return
    rrect(x,x0+6,y0+12,w,h,r,(0,0,0,1),0.15*a); rrect(x,x0,y0,w,h,r,col,a)
def fit(x,txt,size,col,maxw,cx,cy,a=1,wt=b'Black'):
    if a<=0: return
    sp=sprite(txt,size,col,wt); s=min(1,maxw/max(1,sp['adv'])); blit(x,sp,cx,cy,s,a)
def popin(x,cx,cy,k,fn):
    if k<=0: return
    x.save(); x.translate(cx,cy); x.scale(S_(k),S_(k)); fn(); x.restore()
def C(c): return tuple(v/255 for v in c)+(1,)
RED=(0.88,0.2,0.25); GRN=(0.15,0.62,0.42); BLU=(0.13,0.4,0.8); AMB=(0.95,0.6,0.15); GRY=(0.72,0.74,0.8); PUR=(0.55,0.25,0.75)
def person(x,cx,cy,s,c,a=1):
    if a<=0: return
    x.save(); x.translate(cx,cy); x.scale(s,s)
    circle(x,0,-38,24,c+(1,),a); rrect(x,-34,-8,68,60,30,c+(1,),a); x.restore()
def s0(x,t):
    sky(x,t); R.logo_frame(x,t)
    k=back(seg(t,0.3,1.0)); rw=V(5.2); kr=eio(seg(t,rw,rw+1.6))
    def scard():
        radial(x,0,0,260,GOLD,0.35)
        rrect(x,-300,-230,600,460,30,(1,1,1,1),0.97)
        person(x,-170,-110,1.1,BLU)
        blit(x,sprite("الطالب (أ)",30,(14,32,80),b'Black'),80,-130,1,1)
        # chart
        x0,x1,yb=-240,240,160
        poly(x,[(x0,yb),(x1,yb)],(0.8,0.82,0.88,1),1,fill=False,lw=3,close=False)
        v0,v1=0.35,0.65
        p0=(x1-60,yb-260*v0); p1=(x0+60,yb-260*v1)
        if kr<=0:
            blit(x,sprite("٦٥٪",110,(14,32,80),b'Black'),40,40,1,1)
        else:
            blit(x,sprite("٦٥٪",110,(14,32,80),b'Black'),40,40,1,1-kr)
            q=kr; px=lerp(p0[0],p1[0],q); py=lerp(p0[1],p1[1],q)
            poly(x,[p0,(px,py)],GRN+(1,),1,fill=False,lw=10,close=False)
            circle(x,*p0,16,RED+(1,),kr); blit(x,sprite("٣٥٪",34,(200,40,50),b'Black'),p0[0],p0[1]+40,1,kr)
            circle(x,px,py,16,GRN+(1,),1)
            if q>0.95: blit(x,sprite("٦٥٪",34,(30,120,70),b'Black'),p1[0],p1[1]-40,1,1)
            kp=back(seg(t,rw+1.6,rw+2.1))
            if kp>0: popin(x,0,-30,kp,lambda:(rrect(x,-80,-34,160,68,34,GRN+(1,),1),blit(x,sprite("+٣٠",40,(255,255,254),b'Black'),0,0,1,1)))
    popin(x,540,700,k,scard)
    ks=back(seg(t,V(4.08),V(4.5)))*(1-seg(t,rw,rw+0.3))
    if ks>0: x.save(); x.translate(740,880); x.rotate(-0.25); x.scale(S_(ks),S_(ks)); rrect(x,-130,-40,260,80,14,RED+(1,),0.92,fill=False,lw=6); blit(x,sprite("لم يُكرَّم",36,(220,50,60),b'Black'),0,0,1,1); x.restore()
    tl(x,["٦٥٪…","ولم","يُكرَّم"],1110,V(1.52),t,size=76,col=GL,cx=540,out=eio(seg(t,rw-0.3,rw)))
    if t>rw-0.1: tl(x,["لكنه","كان","٣٥٪","في","الاختبار","الأول!"],1110,rw,t,size=64,col=IV,key="٣٥٪",keycol=(255,130,130),cx=540)
def s1(x,t):
    colorbg(x,1,t)
    rep=V(12.16); stop=V(15.36)
    # podium
    cx,cy=540,820
    for j,(dx,h,c) in enumerate(((0,260,GOLD),(-230,190,(0.8,0.82,0.88)),(230,140,(0.85,0.55,0.3)))):
        k=eo(seg(t,V(9.6)+0.15*j,V(9.6)+0.15*j+0.5))
        rrect(x,cx+dx-105,cy-h*k,210,h*k,14,c+(1,) if len(c)==3 else c,1)
        if k>0.5: blit(x,sprite(ar([1,2,3][j]),56,(255,255,254),b'Black'),cx+dx,cy-h*k+60,1,1)
        person(x,cx+dx,cy-h*k-60,1.2,[BLU,PUR,GRN][j],eo(seg(t,V(9.8)+0.15*j,V(9.8)+0.15*j+0.4)))
    # repeat badges
    for j,dx in enumerate((0,-230,230)):
        kk=back(seg(t,rep+0.2*j,rep+0.2*j+0.35))
        hh=[260,190,140][j]
        if kk>0: popin(x,cx+dx+60,cy-hh-110,kk,lambda:(circle(x,0,0,34,(1,1,1,1),1),blit(x,mi(0xe040,40,NAVY),0,0,1,1)))
    # others fading
    ko=eo(seg(t,stop,stop+1.0))
    for j in range(7):
        px=150+j*130; py=1010+12*np.sin(t*2+j)*(1-ko)
        c=tuple(lerp(a,b,ko) for a,b in zip((1,0.85,0.45),(0.55,0.57,0.65)))
        person(x,px,py,0.8,c,1-0.5*ko)
    tl(x,["نكرّم","الأعلى","درجة","فقط؟"],1290,V(9.28),t,size=70,col=IV,key="الأعلى",keycol=GL)
    caption_seq(x,t,1400,[(12.16,["نفس","الطلبة","كل","مرة"],"نفس"),(15.36,["والباقون","يتوقفون"],"يتوقفون")],size=62)
def s2(x,t):
    colorbg(x,2,t)
    card(x,60,410,960,770,1)
    blit(x,sprite("قِس الفرق… لا الرقم وحده",34,(14,32,80),b'Black'),540,465,1,1)
    for j,(nm,a,b,c) in enumerate((("الطالب (ب)",0.92,0.94,BLU),("الطالب (أ)",0.35,0.65,GRN))):
        cx=[780,300][j]; base=1000
        k1=eo(seg(t,V(19.6)+0.3*j,V(19.6)+0.3*j+0.6)); k2=eo(seg(t,V(20.6)+0.3*j,V(20.6)+0.3*j+0.8))
        for q,(v,kk,col) in enumerate(((a,k1,GRY),(b,k2,c))):
            bx=cx+(70 if q==0 else -70); h=420*v*kk
            rrect(x,bx-55,base-h,110,h,12,col+(1,),1)
            if kk>0.1: blit(x,sprite(pct(v*kk),26,(30,30,60),b'Black'),bx,base-h-22,1,1)
            blit(x,sprite(["السابق","الحالي"][q],22,(90,90,110),b'Black'),bx,base+26,1,1)
        blit(x,sprite(nm,30,(14,32,80),b'Black'),cx,base+75,1,1)
        kd=back(seg(t,V(22.4)+0.2*j,V(22.4)+0.2*j+0.4))
        if kd>0:
            d=int(round((b-a)*100)); col=GRN if d>=20 else (0.5,0.5,0.6)
            popin(x,cx,560,kd,lambda d=d,col=col:(rrect(x,-90,-40,180,80,40,col+(1,),1),blit(x,sprite("+"+ar(d),44,(255,255,254),b'Black'),0,0,1,1)))
    kt=back(seg(t,V(26.08),V(26.5)))
    if kt>0: popin(x,300,660,kt,lambda:(circle(x,0,0,50,LGOLD,1),blit(x,mi(0xe838,56,NAVY),0,0,1,1)))
    tl(x,["قِس","الفرق…","لا","الرقم","وحده"],1290,V(19.28),t,size=66,col=IV,key="الفرق…",keycol=GL)
    caption_seq(x,t,1400,[(22.12,["+٣٠","درجة","=","جهد","حقيقي"],"+٣٠"),(24.56,["يستحق","الاحتفاء"],"الاحتفاء")],size=62)
CATS=[("الأعلى أداءً",0xe838,29.92,GOLD),("الأكثر تقدّمًا",0xe8e5,31.52,GRN),("الأكثر مثابرة",0xe7fd,33.24,PUR)]
def s3(x,t):
    colorbg(x,3,t)
    for i,(nm,ic,w,c) in enumerate(CATS):
        kk=back(seg(t,V(w)-0.1,V(w)+0.4)); cy=520+i*200
        def crd(nm=nm,ic=ic,c=c,i=i):
            rrect(x,-450,-85,900,170,30,(1,1,1,1),1)
            col=c if len(c)==4 else c+(1,)
            circle(x,360,0,62,col,1); blit(x,mi(ic,64,(255,255,254)),360,0,1,1)
            blit(x,sprite(nm,40,(14,32,80),b'Black'),60,-8 if i<2 else -30,1,1)
            if i==2:
                for j,(lab,ic2,w2) in enumerate((("حضور",0xe614,35.28),("واجبات",0xe873,35.92),("تحسّن مستمر",0xe8e5,36.96))):
                    k2=back(seg(t,V(w2),V(w2)+0.35))
                    if k2>0:
                        x.save(); x.translate([180,-20,-250][j],40); x.scale(S_(k2),S_(k2)); rrect(x,-95,-24,190,48,24,(0.93,0.9,1,1),1)
                        blit(x,mi(ic2,26,(110,60,170)),65,0,1,1); blit(x,sprite(lab,20,(80,40,130),b'Black'),-15,0,1,1); x.restore()
        popin(x,540,cy,kk,crd)
        kmd=back(seg(t,V(w)+0.2,V(w)+0.6))
        if kmd>0: popin(x,130,cy-60,kmd,lambda:(circle(x,0,0,34,LGOLD,1),blit(x,mi(0xea23 if False else 0xe8e8,40,NAVY),0,0,1,1)))
    tl(x,["ثلاث","فئات","للتكريم"],1290,V(27.28),t,size=72,col=IV,key="فئات",keycol=GL)
ROWS=[("ط١",88,90),("ط٢",35,65),("ط٣",72,74),("ط٤",50,71),("ط٥",95,94),("ط٦",61,62),("ط٧",40,58),("ط٨",79,80)]
def s4(x,t):
    colorbg(x,4,t)
    fx=V(42.88); fill=V(47.2); srt=V(48.36)
    def draw(x):
        ks=eio(seg(t,srt,srt+1.2))
        order=sorted(range(8),key=lambda i:-(ROWS[i][2]-ROWS[i][1]))
        pos={i:lerp(i,order.index(i),ks) for i in range(8)}
        nfill=int(cl((t-fill)/0.8)*8.99)
        cols=[("الرمز",[None]*8,0.8,(20,20,20)),("السابقة",[None]*8,0.8,(20,20,20)),("الحالية",[None]*8,0.8,(20,20,20)),("التقدّم",[None]*8,1.0,(20,20,20)),("",[None]*8,1.5,(0,0,0))]
        hl={3:((1,0.9,0.5,1),0.6*eo(seg(t,V(41.24),V(41.6))))}
        widths=draw_window(x,t,"تكريم_التقدّم",cols,sel=(3,3,2,2) if fx<t<fill else None,formula="=C2-B2" if t>fx else "",namebox="D2",tabs=[("الدرجات",True,False,1)],hl_cols=hl,
                           cell_fx=((3,2),"=C2-B2") if fx<t<fill else None)
        for i,(c,a,b) in enumerate(ROWS):
            r=2+pos[i]; cyy=WY+R0+(r-0.5)*RH
            for ci,v in enumerate((c,str(a),str(b))):
                cx_,_=cellc(widths,ci,2); blit(x,sprite(v,22,(20,20,20),b'Bold',rtl=(ci==0)),cx_,cyy,1,1)
            if i<nfill or ks>0:
                d=b-a; g=(0,128,0) if d>=10 else ((90,90,90) if d>=0 else (192,0,0))
                if d>=15 and t>srt+1.3: a0,b0=colx(widths,3); x.rectangle(a0+2,cyy-RH/2+2,b0-a0-4,RH-4); rgba((0.78,0.94,0.81,1),1,x); x.fill()
                cx_,_=cellc(widths,3,2); blit(x,sprite(("+" if d>0 else "")+str(d),24,g,b'Black',rtl=False),cx_,cyy,1,1)
        if t>srt+1.3:
            for k in range(3):
                kk=back(seg(t,srt+1.3+0.15*k,srt+1.65+0.15*k)); a0,b0=colx(widths,4)
                if kk>0: x.save(); x.translate((a0+b0)/2,WY+R0+(k+1.5)*RH); x.scale(S_(kk),S_(kk)); circle(x,0,0,22,LGOLD,1); blit(x,sprite(ar(k+1),22,NAVY,b'Black'),0,-1,1,1); x.restore()
        if srt-0.6<t<srt+0.6:
            menu(x,WX+WW-300,WY+180,["فرز من الأكبر للأصغر","فرز من الأصغر للأكبر"],0,eo(seg(t,srt-0.6,srt-0.4))*(1-seg(t,srt+0.3,srt+0.6)))
    screen(x,t,draw,FULL)
    tl(x,["عمود","في","الإكسل"],1290,V(41.24),t,size=72,col=IV,key="الإكسل",keycol=GL)
    caption_seq(x,t,1400,[(42.88,["التقدّم","=","الحالية","−","السابقة"],"التقدّم"),(48.36,["ثم","رتّب","تنازليًا"],"تنازليًا")],size=58)
def s5(x,t):
    colorbg(x,5,t)
    items=[(51.76,"cert"),(53.72,"msg"),(55.72,"board")]
    cur=0
    for i,(w,_) in enumerate(items):
        if t>=V(w)-0.1: cur=i
    for i,(w,kind) in enumerate(items):
        kk=back(seg(t,V(w)-0.1,V(w)+0.4))
        if kk<=0: continue
        fo=1 if i==cur else 0.0
        if i<cur:
            q=eio(seg(t,V(items[i+1][0])-0.2,V(items[i+1][0])+0.4)); cx=lerp(540,[820,540,260][i],q); cy=lerp(760,1110,q); s=lerp(1,0.32,q)
        else: cx,cy,s=540,760,1
        x.save(); x.translate(cx,cy); x.scale(S_(kk)*s,S_(kk)*s)
        if kind=="cert":
            rrect(x,-380,-260,760,520,24,(1,0.98,0.92,1),1); rrect(x,-350,-230,700,460,18,(0.85,0.65,0.2,1),1,fill=False,lw=6)
            blit(x,sprite("شهادة بطل التقدّم",56,(14,32,80),b'Black'),0,-130,1,1)
            blit(x,sprite("تُمنح للطالب (أ) تقديرًا لتقدّمه",30,(90,70,30),b'Bold'),0,-40,1,1)
            blit(x,sprite("من ٣٥٪ إلى ٦٥٪",44,(30,120,70),b'Black'),0,40,1,1)
            circle(x,0,160,60,GOLD if len(GOLD)==4 else GOLD+(1,),1); blit(x,mi(0xe8e5,64,(255,255,254)),0,160,1,1)
        elif kind=="msg":
            rrect(x,-380,-240,760,480,30,(0.93,0.97,0.94,1),1)
            circle(x,-300,-170,40,GRN+(1,),1); blit(x,mi(0xe7fd,44,(255,255,254)),-300,-170,1,1); blit(x,sprite("إلى وليّ الأمر",32,(14,32,80),b'Black'),40,-170,1,1)
            rrect(x,-330,-100,660,290,24,(1,1,1,1),1)
            for j,line in enumerate(["نسعد بإبلاغكم أن ابنكم تقدّم","٣٠ درجة هذا الفصل 🌟","شكرًا لدعمكم المستمر"]):
                reveal(x,line.replace(" 🌟",""),300,-40+j*80,34,cl((t-V(53.9)-0.5*j)/0.6))
        else:
            rrect(x,-400,-260,800,520,20,(0.35,0.22,0.12,1),1); rrect(x,-375,-235,750,470,12,(0.12,0.3,0.22,1),1)
            blit(x,sprite("لوحة شرف التقدّم",48,(255,230,150),b'Black'),0,-170,1,1)
            for j in range(6):
                px=-240+(j%3)*240; py=-40+(j//3)*150; k2=back(seg(t,V(56.4)+0.12*j,V(56.4)+0.12*j+0.35))
                if k2>0: x.save(); x.translate(px,py); x.scale(S_(k2),S_(k2)); rrect(x,-95,-60,190,120,14,(1,1,1,1),1); blit(x,mi(0xe838,40,(230,170,30)),0,-22,1,1); blit(x,sprite("+"+ar([30,21,18,15,12,10][j]),30,(30,120,70),b'Black'),0,30,1,1); x.restore()
        x.restore()
    tl(x,["وكرّم","ببساطة"],1290,V(50.08),t,size=74,col=IV,key="ببساطة",keycol=GL)
    caption_seq(x,t,1400,[(51.76,["شهادة","بطل","التقدّم"],"بطل"),(53.72,["رسالة","لولي","الأمر"],"رسالة"),(55.72,["لوحة","شرف","للتقدّم"],"لوحة")],size=60)
def s6(x,t):
    colorbg(x,6,t)
    # steps with student climbing
    for j in range(5):
        k=eo(seg(t,V(59.3)+0.1*j,V(59.3)+0.1*j+0.4))
        rrect(x,180+j*150,1050-j*110,150,110+j*110,10,(1,1,1,1),0.25+0.1*j*k)
    q=eio(seg(t,V(59.6),V(62.9))); st=q*4.0; j=int(min(st,4)); fr=st-j
    px=255+lerp(j*150,min(j+1,4)*150,fr); py=1050-lerp(j*110,min(j+1,4)*110,fr)-80-40*np.sin(np.pi*fr)
    person(x,px,py,1.5,LGOLD[:3] if len(LGOLD)==4 else LGOLD)
    ke=back(seg(t,V(61.36),V(61.8)))
    if ke>0: popin(x,300,560,ke,lambda:(circle(x,0,0,70,(1,1,1,1),1),blit(x,mi(0xe8f4,76,NAVY),0,0,1,1)))
    kf=back(seg(t,V(62.96),V(63.4)))
    if kf>0: popin(x,820,520,kf,lambda:(circle(x,0,0,70,LGOLD,1),blit(x,mi(0xe153,70,NAVY),0,0,1,1)))
    tl(x,["حين","يرى","تقدّمه"],1290,V(59.24),t,size=74,col=IV,key="تقدّمه",keycol=GL)
    tl(x,["يحاول","من","جديد"],1400,V(62.24),t,size=74,col=GL)
def s7(x,t):
    sky(x,t,warm=0.3); t0=V(64.0); k=eo(seg(t,t0-0.3,t0+0.6))
    sparkles(x,540,700,300,k,t,12)
    kb=back(seg(t,t0-0.2,t0+0.5))
    if kb>0: popin(x,540,700,kb,lambda:(radial(x,0,0,340,GOLD,0.45),circle(x,0,0,140,LGOLD,1),blit(x,mi(0xe8e5,150,NAVY),0,0,1,1)))
    tl(x,["كرّم","التقدّم…"],1080,t0,t,size=80,col=GL,cx=540,out=eio(seg(t,V(65.0),V(65.3))))
    if t>V(65.1): bubble_q(x,t,V(65.2),["من","الطالب","الذي"],["فاجأك","بتقدّمه؟"],V(66.4),V(67.52),"الطالب")
DINGS=[(1.52,1047),(4.08,1047),(6.8,1568),(9.6,1319),(12.16,1047),(15.36,1047),(18.2,1568),(22.4,1760),(26.08,1976),(27.28,1568),(29.92,1175),(31.52,1319),(33.24,1397),(35.28,1568),(35.92,1568),(36.96,1760),(38.96,1568),(42.88,1319),(48.36,1760),(50.08,1568),(51.76,1175),(53.72,1319),(55.72,1397),(59.24,1568),(62.96,1976),(64.0,1760)]

SCENES=[s0,s1,s2,s3,s4,s5,s6,s7]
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
