from PIL import Image, ImageFilter
import numpy as np
U='/root/.claude/uploads/460e1a90-1eeb-5447-b779-a1b6b2db33f1/'
def trim(im):
    a=np.array(im)[...,3]; ys,xs=np.where(a>8)
    return im.crop((xs.min(),ys.min(),xs.max()+1,ys.max()+1))
sch=trim(Image.open(U+'63f86083-image.png').convert('RGBA'))
moe=Image.open(U+'465f5a5a-image.png').convert('RGBA')
a=np.array(moe).astype(float)
r,g,b=a[...,0],a[...,1],a[...,2]
dark=(r<110)&(g<110)&(b<110)          # black text -> white (official white version on dark bg)
a[dark,0:3]=255
moe=trim(Image.open('slogo11/moe_full.png').convert('RGBA'))
vis=trim(Image.open('slogo11/vision_full.png').convert('RGBA'))
sch.save('slogo12/school_full.png'); moe.save('slogo12/moe_full.png')
def fit(im,h,wmax=9999):
    s=min(h/im.height,wmax/im.width); return im.resize((round(im.width*s),round(im.height*s)),Image.LANCZOS)
def shadow(canvas):
    al=canvas.split()[3].filter(ImageFilter.GaussianBlur(6)).point(lambda v:int(v*0.6))
    sh=Image.new('RGBA',canvas.size,(0,0,0,0)); sh.putalpha(al)
    out=Image.new('RGBA',canvas.size,(0,0,0,0)); out.alpha_composite(sh,(0,0)); out.alpha_composite(canvas); return out
S=3  # supersample
# strip 718x202 : vision | school | moe  (RTL reading: moe at right)
W,H=718*S,202*S; c=Image.new('RGBA',(W,H),(0,0,0,0))
items=[fit(vis,150*S,230*S),fit(sch,180*S,210*S),fit(moe,150*S,240*S)]
gap=(W-sum(i.width for i in items))//4; x=gap
for i in items: c.alpha_composite(i,(x,(H-i.height)//2)); x+=i.width+gap
c=c.resize((718,202),Image.LANCZOS); shadow(c).save('slogo12/strip.png')
# corner 386x200 : school + waritat
W,H=386*S,200*S; c=Image.new('RGBA',(W,H),(0,0,0,0))
s1=fit(sch,170*S,220*S); w1=fit(Image.open('slogo11/waritat.png').convert('RGBA'),128*S)
c.alpha_composite(s1,(10*S,(H-s1.height)//2)); c.alpha_composite(w1,(W-w1.width-12*S,(H-w1.height)//2))
c=c.resize((386,200),Image.LANCZOS); shadow(c).save('slogo12/corner.png')
bg=Image.open('pt/gd.jpg').convert('RGBA').crop((90,800,990,1300)).resize((1200,700))
bg.alpha_composite(Image.open('slogo12/strip.png').resize((1077,303)),(60,20))
bg.alpha_composite(Image.open('slogo12/corner.png').resize((579,300)),(60,360)); bg.save('pt/newlogo.png')
