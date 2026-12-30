s=open('film/thm8.js').read()
def r(a,b,n=1):
    global s
    assert s.count(a)==n,(s.count(a),a[:70]);s=s.replace(a,b)
r('لآلئُ صنعها الاجتهاد','فرائدُ صنعها الاجتهاد',2)
r('لآلئ أم مالك… بريقُ البداية','فرائد أم مالك… تميّزٌ لا يتكرر',2)
r("ribbon('لآلئ أم مالك',-195,60)","ribbon('فرائد أم مالك',-195,60)")
r("fillText('139'","fillText('144'");r("C.length<139","C.length<144");r("25/139","25/144");r("(i/139)","(i/144)")
r("${n} لؤلؤة","${n} فريدة")
# every farida has her own colour
r("function num139","const AQUA=['#ffffff','#d5f7f4','#63c6c9','#1d6c7a'],BLUE=['#ffffff','#d6e4ff','#7fa2ec','#2c4796'],RUBY=['#ffffff','#ffd0e2','#e4709f','#8d1f55'];\nfunction num139")
r("i%7==0?ROSE:i%7==3?VIO:i%2?PEAR:GOLD","[GOLD,AQUA,PEAR,RUBY,GOLD,VIO,BLUE][i%7]")
r("P==VIO?'#d9c0ff':null","P==VIO?'#d9c0ff':P==AQUA?'#a9ece8':P==BLUE?'#b4ccff':P==RUBY?'#ffb0cf':null")
r("RP=[VIO,PEAR,ROSE,SILV,GOLD]","RP=[VIO,AQUA,RUBY,BLUE,GOLD]")
r("L5.slice(0,5)","L5.slice(0,7)");r("L5.slice(5)","L5.slice(7)");r("a.at(-1)+q.length],[5])","a.at(-1)+q.length],[7])")
r("gap=N<8?178:167,y0=N<8?560:488","gap=N>8?149:167,y0=N>8?484:488");r("Rr=57,X=972","Rr=N>8?52:57,X=972");r("band(X-4,y+4,.435,.335,","band(X-4,y+4,.435,N>8?.3:.335,")
r("[1,0,3,2,4].forEach","[1,0,5,4,3,2,6].forEach")
# groups of any size: two are stacked, four stand in rows with the pearl at the right
r("D=SH.duo.find(d=>d[0]==k||d[1]==k),first=D&&D[0]==k,last=D&&!first","D=SH.duo.find(d=>k>=d[0]&&k<=d[1]),last=D&&D[1]==k,first=D&&!last,nk=D?k-D[0]:0,four=D&&D[1]-D[0]>1")
r("(first?.1:.25)","(four?.1+nk*.13:first?.1:.25)")
r("if(D&&m>0){","if(four&&m>0){const Y=478+nk*338;x=lp(first?905:x,905,m);y=lp(first?-420:y,Y,m);Rr=lp(first?128:Rr,128,m);rb=first?y+262:1262}else if(D&&m>0){")
r("first||!D?1100:1500","(first&&!four)||!D?1100:1500",2)
r("sv(()=>{c.globalAlpha*=ba;band(540,","if(!four||!back2)sv(()=>{c.globalAlpha*=ba*(four?cl(1-m*2.2):1);band(540,")
r(" orb(false);jewel(x,y,Rr,P,",""" if(four&&m>0)sv(()=>{c.globalAlpha*=al;band(x-20,y+22,.40,.36,eo((u-D[2]-.55-nk*.13)/.6),t+nk*.6,L5[k][1],1)});
 orb(false);jewel(x,y,Rr,P,""")
r("c.translate(540,lp(1078,rb-124,m)-(m>0?0:gone*1100));c.scale(g*lp(1,.86,m),g*lp(1,.86,m))","c.translate(four?lp(540,500,m):540,four&&m>0?lp(first?y-104:1078,y-104,m):lp(1078,rb-124,m)-(m>0?0:gone*1100));const gs=g*lp(1,four?.74:.86,m);c.scale(gs,gs)")
r("side?ZU:128","side?(k==.40?ZU*.86:ZU):128")
open('film/thm9.js','w').write(s)
open('film/thm9.html','w').write(open('film/thm8.html').read().replace('sched8.js','sched9.js').replace('thm8.js','thm9.js'))
