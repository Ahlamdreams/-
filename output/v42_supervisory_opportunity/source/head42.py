STEPN=["الرصيد","الحقيبة","القراءة","الخطوة"]
STEPT=[7.44,19.44,44.56,52.64]
def progress(x,t):
    a=eo(seg(t,SC[2]-0.2,SC[2]+0.4))*(1-eio(seg(t,SC[7]-0.1,SC[7]+0.4)))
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
