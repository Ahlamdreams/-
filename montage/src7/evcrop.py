from PIL import Image, ImageFilter
C = {  # page: (x0,y0,x1,y1) in 531x376 thumb coords
 'v59':(216,150,366,373),'v58':(150,150,292,375),'v57':(212,148,328,374),
 'v54':(199,167,363,371),'v55':(169,147,396,376),'v52':(115,155,450,357),
 'v62':(3,152,527,362),'v75':(5,145,527,367),'v68':(107,155,423,350),'v73':(190,152,322,350),
 'v74':(90,160,365,350),'v51':(10,178,500,318),'c34':(105,168,480,340),'c36':(200,185,318,365),
 'a06':(25,255,248,395),'v69':(5,188,475,347),
}
for k,b in C.items():
    im=Image.open(f'ev/{k}.png').convert('RGB').crop(b)
    im=im.resize((im.width*3,im.height*3),Image.LANCZOS).filter(ImageFilter.UnsharpMask(2,60,2))
    im.save(f'evc/{k}.jpg',quality=93)
    print(k,im.size)
