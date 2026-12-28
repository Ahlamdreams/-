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
