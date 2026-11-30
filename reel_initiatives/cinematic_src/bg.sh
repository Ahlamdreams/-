set -e
V="scale=1080:1920:flags=lanczos,unsharp=5:5:0.6,fps=30,format=yuv420p"
C="crop=ih*9/16:ih"
CB="crop=iw*0.93:ih*0.93,crop=ih*9/16:ih"
O="-c:v libx264 -crf 18 -preset fast -an"
ffmpeg -v error -y -i v1.mp4 -vf "$C,setpts=1.66*PTS,$V" -t 13.2 $O s0.mp4
ffmpeg -v error -y -i v2.mp4 -vf "$C,setpts=2.06*PTS,$V" -t 16.4 $O s1.mp4
# form: crisp then blurred, pingpong
ffmpeg -v error -y -i v3.mp4 -vf "$C,setpts=2*PTS,$V" -t 16 $O f.mp4
ffmpeg -v error -y -i f.mp4 -vf reverse $O fr.mp4
printf "file f.mp4\nfile fr.mp4\nfile f.mp4\n" > fl.txt
ffmpeg -v error -y -f concat -i fl.txt -c copy fcat.mp4
ffmpeg -v error -y -i fcat.mp4 -filter_complex "[0:v]split[a][b];[b]gblur=sigma=22,eq=brightness=-0.18:saturation=0.8[bb];[a][bb]xfade=transition=fade:duration=1.2:offset=5.4,format=yuv420p" -t 31.8 $O s2.mp4
# days: blurred school pingpong
ffmpeg -v error -y -i v4.mp4 -vf "$CB,setpts=2*PTS,$V" -t 16 $O d.mp4
ffmpeg -v error -y -i d.mp4 -vf reverse $O dr.mp4
printf "file d.mp4\nfile dr.mp4\nfile d.mp4\nfile dr.mp4\nfile d.mp4\n" > dl.txt
ffmpeg -v error -y -f concat -i dl.txt -c copy dcat.mp4
ffmpeg -v error -y -i dcat.mp4 -filter_complex "[0:v]split[a][b];[b]gblur=sigma=26,eq=brightness=-0.22:saturation=0.75[bb];[a][bb]xfade=transition=fade:duration=1.5:offset=1.2,format=yuv420p" -t 64.7 $O s3.mp4
ffmpeg -v error -y -i v5.mp4 -vf "crop=ih*9/16:ih:(iw-ow)/2+110:0,setpts=1.05*PTS,$V" -t 8.4 $O s4.mp4
ffmpeg -v error -y -i v6.mp4 -vf "$CB,setpts=2*PTS,$V,tpad=stop_mode=clone:stop_duration=6" -t 20.5 $O s5.mp4
# xfade chain
ffmpeg -v error -y -i s0.mp4 -i s1.mp4 -i s2.mp4 -i s3.mp4 -i s4.mp4 -i s5.mp4 -filter_complex "\
[0][1]xfade=transition=fade:duration=0.6:offset=12.6[x1];\
[x1][2]xfade=transition=fadeblack:duration=0.6:offset=28.4[x2];\
[x2][3]xfade=transition=fade:duration=0.6:offset=59.6[x3];\
[x3][4]xfade=transition=fadeblack:duration=0.6:offset=123.7[x4];\
[x4][5]xfade=transition=fade:duration=0.6:offset=131.5,format=yuv420p[v]" -map "[v]" -c:v libx264 -crf 18 -preset medium bg.mp4
ffprobe -v error -show_entries format=duration -of csv=p=0 bg.mp4
