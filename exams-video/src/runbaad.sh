N=1396;n=349;M=/home/user/-/exams-video/baad-alnatija-reels-9x16.mp4
for k in 0 1 2 3; do a=$((k*n)); b=$((k==3?N:a+n)); (node render-range.js baad 1920 range $a $b && ffmpeg -nostdin -v error -y -framerate 30 -start_number $a -i baad1920/%04d.jpg -frames:v $((b-a)) -vf "scale=out_color_matrix=bt709:out_range=tv,format=yuv420p" -c:v libx264 -profile:v high -crf 20 -maxrate 10M -bufsize 20M -preset fast -g 60 -colorspace bt709 -color_primaries bt709 -color_trc bt709 bp_$k.mp4) & done; wait
for k in 0 1 2 3; do echo "file bp_$k.mp4"; done > bp.txt
ffmpeg -nostdin -v error -y -f concat -i bp.txt -i ../aud/baad.wav -map 0:v -map 1:a -c:v copy -c:a aac -b:a 192k -ar 48000 -movflags +faststart -shortest $M; ls -la $M
ffprobe -v error -show_entries stream=width,height,nb_frames,duration -of csv $M
ffmpeg -nostdin -hide_banner -nostats -i $M -vf "scale=270:-2,blackdetect=d=0.1,freezedetect=n=-60dB:d=0.7" -af "silencedetect=n=-45dB:d=0.6,ebur128=peak=true:framelog=quiet" -f null - 2>&1 | grep -E "silence_|I: |Peak:|black_|freeze_"
ffmpeg -nostdin -v error -y -i $M -vf "fps=1/2,scale=290:-2,tile=8x3" -frames:v 1 baad.jpg
