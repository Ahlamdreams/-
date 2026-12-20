mk(){ id=$1; y0=$2; y1=$3; D=6.0
 p="min(max((t-0.5)/4.3,0),1)"; e="(3*pow($p,2)-2*pow($p,3))"
 ffmpeg -v error -y -loop 1 -framerate 30 -t $D -i ar/w/tf$id.png -loop 1 -framerate 30 -t $D -i ear2/e$id.png -filter_complex \
 "[1:v]scale=1240:-2:flags=lanczos,crop=1240:698:0:'$y0+($y1-$y0)*$e'[s];[0:v][s]overlay=340:138,format=yuv420p" \
 -t $D -r 30 -c:v libx264 -crf 14 -preset fast ar/v/tv$id.mp4 && echo ok $id
}
mk 01 0 330; mk 05 20 520; mk 06 20 540; mk 09 20 540; mk 11 20 520; mk 14 20 520
