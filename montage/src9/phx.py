import numpy as np, os
from PIL import Image, ImageDraw
from scipy import ndimage as nd
os.makedirs('ph',exist_ok=True)
K=3000/1400
R=[('h1',2,1290,1700),('h1',3,1290,1700),('h1',4,1290,1700),('h1',7,1290,1720),('h1',9,1480,1800),('h1',10,1350,1760),('h1',11,1330,1720),('h1',12,1330,1720),('h1',13,1320,1680),
   ('h1',6,120,1720),('h1',8,120,1720),('h1',16,120,1720),('h1',17,120,1720),('h1',18,120,1720),('h1',19,300,1720),('h1',21,300,1720),
   ('h3',3,1230,1650),('h3',5,1420,1760),('h3',4,120,1720),('h3',6,120,1720),('h3',7,120,1720),('h3',8,120,1720),('h3',9,120,1720),('h3',10,120,1720),('h3',11,120,1720),('h3',12,120,1720),('h3',13,120,1720),('h3',14,120,1720)]
tiles=[]
for d,p,y0,y1 in R:
    im=Image.open(f'{d}/{p:04d}.jpg').convert('RGB'); 
    sc=4; Y0,Y1=int(y0*K),int(y1*K); X0,X1=int(60*K),int(1340*K)
    a=np.asarray(im.crop((X0,Y0,X1,Y1)).resize(((X1-X0)//sc,(Y1-Y0)//sc))).astype(float)
    bg=np.median(a.reshape(-1,3),axis=0)
    diff=np.abs(a-bg).sum(2)
    g=a.mean(2); v=nd.uniform_filter(g*g,5)-nd.uniform_filter(g,5)**2
    m=(diff>70)|(v>200)
    m=nd.binary_closing(m,iterations=3); m=nd.binary_fill_holes(m); m=nd.binary_opening(m,iterations=4)
    lab,n=nd.label(m)
    for i,sl in enumerate(nd.find_objects(lab)):
        h=(sl[0].stop-sl[0].start)*sc; w=(sl[1].stop-sl[1].start)*sc
        if h<220 or w<220: continue
        if w>2300 and h<600: continue
        box=(X0+sl[1].start*sc,Y0+sl[0].start*sc,X0+sl[1].stop*sc,Y0+sl[0].stop*sc)
        nm=f'{d[1]}p{p}_{i}'
        c=im.crop(box); c.save(f'ph/{nm}.jpg',quality=93)
        c.thumbnail((300,300));tiles.append((nm,c,w,h))
cols=10;rows=(len(tiles)+cols-1)//cols
S=Image.new('RGB',(cols*310,rows*330),'gray');dr=ImageDraw.Draw(S)
for i,(nm,t,w,h) in enumerate(tiles):
    S.paste(t,((i%cols)*310,(i//cols)*330));dr.text(((i%cols)*310+3,(i//cols)*330+305),f'{nm} {w}x{h}',fill='yellow',font_size=17)
S.save('phsheet.jpg',quality=80);print(len(tiles),S.size)
