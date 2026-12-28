import subprocess,numpy as np
D=15.0;HIT=6.1
x=np.frombuffer(subprocess.run("ffmpeg -v error -i mu_teaser.mp3 -f f32le -ac 1 -ar 48000 -".split(),capture_output=True).stdout,np.float32)
e=np.array([np.sqrt((x[i:i+960]**2).mean()) for i in range(0,len(x)-960,480)]);k=max(range(700,790),key=lambda i:e[i+1:i+8].mean()-e[i-8:i].mean());off=k/100-HIT;print("hit",k/100,"trim",off)
S=[(.1,1.3,.5),(1.56,4.45,2.1),(4.62,5.84,6.2),(6.12,10.8,7.45),(10.98,11.84,12.2)];n=len(S)
g=f"[1]aformat=channel_layouts=stereo:sample_rates=48000,asplit={n}"+"".join(f"[q{i}]" for i in range(n))+";"
for i,(a,b,t) in enumerate(S):g+=f"[q{i}]atrim={a}:{b},asetpts=PTS-STARTPTS,afade=t=in:d=0.02,afade=t=out:st={b-a-.05:.2f}:d=0.05,volume={[1.7,1.25,1.1,1,1.2][i]},adelay={int(t*1000)}:all=1[d{i}];"
g+="".join(f"[d{i}]" for i in range(n))+f"amix=inputs={n}:normalize=0:duration=longest,highpass=f=80,loudnorm=I=-15:TP=-2,aresample=48000,aecho=1:0.95:60:0.12,apad,atrim=0:{D},asplit[v1][v2];[0]atrim={off}:{off+D},asetpts=PTS-STARTPTS,volume='if(lt(t,5.6),2.2,if(lt(t,6),2.2-3.1*(t-5.6),.96))':eval=frame,apad,atrim=0:{D}[m];[m][v1]sidechaincompress=threshold=0.06:ratio=2.4:attack=100:release=500[md];[md][v2]amix=inputs=2:normalize=0,volume=1.1,afade=t=out:st={D-.8}:d=0.8,alimiter=limit=0.83:level=0[x]"
subprocess.run(["ffmpeg","-nostdin","-v","error","-y","-i","mu_teaser.mp3","-i","vo_teaser.mp3","-filter_complex",g,"-map","[x]","-t",str(D),"teaser.wav"],check=True)
