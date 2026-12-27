import subprocess
J=[("bag.wav","vo_bag.mp3",28,"bag_vo.wav",[(0,1.95,.6),(3.0,6.2,4.6),(7.03,8.75,9.0),(9.1,11.0,14.4),(11.45,12.85,18.6),(13.23,14.83,22.9)]),
("m1.wav" if 0 else "waraqa.mp3","vo_war.mp3",30,"war_vo.wav",[(.3,3.4,.8),(4.27,6.64,4.8),(7.7,9.45,9.3),(10.03,11.85,15.6),(12.75,14.5,19.6),(15.07,16.75,24.2),(17.48,20.56,26.2)])]
P=[]
for m,v,D,o,S in J:
    n=len(S); f=f"[1]aformat=channel_layouts=stereo:sample_rates=48000,asplit={n}"+"".join(f"[s{i}]" for i in range(n))+";"
    for i,(a,b,t) in enumerate(S):
        f+=f"[s{i}]atrim={a}:{b},asetpts=PTS-STARTPTS,afade=t=in:d=0.04,afade=t=out:st={b-a-.08:.2f}:d=0.08,adelay={int(t*1000)}:all=1[d{i}];"
    f+="".join(f"[d{i}]" for i in range(n))+f"amix=inputs={n}:normalize=0:duration=longest,highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.10,apad,atrim=0:{D},asplit[v1][v2];"
    f+=f"[0]aformat=channel_layouts=stereo:sample_rates=48000,volume=0.5,apad,atrim=0:{D}[m];[m][v1]sidechaincompress=threshold=0.05:ratio=2.2:attack=120:release=700[md];[md][v2]amix=inputs=2:normalize=0,volume=1.25,alimiter=limit=0.83:level=0[x]"
    P.append(subprocess.Popen(["ffmpeg","-v","error","-y","-i",m,"-i",v,"-filter_complex",f,"-map","[x]","-t",str(D),o]))
[p.wait() for p in P]
