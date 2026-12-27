import subprocess
# music, voice, sfx, out, [(from,to,at)]
J=[("mu_train_ext.wav","vo_train.mp3","sfx_train.mp3",.30,"train_mix.wav",[(.08,5.22,.7),(5.6,10.68,6.0),(10.91,12.88,12.0),(13.02,16.15,14.1),(16.3,18.72,17.9),(18.86,21.44,22.2)]),
("mu_lan.mp3","vo_lan.mp3","pencil.mp3",.35,"lantern_mix.wav",[(.08,3.6,.9),(3.75,6.14,6.1),(6.22,8.25,9.9),(8.39,12.56,13.6),(12.76,15.86,18.5),(15.98,18.66,23.0)])]
D=28;P=[]
for m,v,s,sv,o,S in J:
    n=len(S);f=f"[1]aformat=channel_layouts=stereo:sample_rates=48000,asplit={n}"+"".join(f"[s{i}]" for i in range(n))+";"
    for i,(a,b,t) in enumerate(S): f+=f"[s{i}]atrim={a}:{b},asetpts=PTS-STARTPTS,afade=t=in:d=0.03,afade=t=out:st={b-a-.08:.2f}:d=0.08,adelay={int(t*1000)}:all=1[d{i}];"
    f+="".join(f"[d{i}]" for i in range(n))+f"amix=inputs={n}:normalize=0:duration=longest,highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.10,apad,atrim=0:{D},asplit[v1][v2];"
    f+=f"[0]aformat=channel_layouts=stereo:sample_rates=48000,volume=0.5,apad,atrim=0:{D}[m0];[2]aformat=channel_layouts=stereo:sample_rates=48000,volume={sv},afade=t=out:st=4.2:d=1.8,apad,atrim=0:{D}[sx];[m0][sx]amix=inputs=2:normalize=0[m];[m][v1]sidechaincompress=threshold=0.05:ratio=2.2:attack=120:release=700[md];[md][v2]amix=inputs=2:normalize=0,volume=1.25,afade=t=out:st=27.2:d=0.8,alimiter=limit=0.83:level=0[x]"
    P.append(subprocess.Popen(["ffmpeg","-v","error","-y","-i",m,"-i",v,"-i",s,"-filter_complex",f,"-map","[x]","-t",str(D),o]))
[p.wait() for p in P]
