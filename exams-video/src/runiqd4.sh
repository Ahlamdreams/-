N=2181;n=546;O=/home/user/-/exams-video;M=$O/iqd-umm-malik-elevenlabs-reels-9x16.mp4
for k in 0 1 2 3; do a=$((k*n)); b=$((k==3?N:a+n)); (node render-range.js iqd4 1920 range $a $b && ffmpeg -nostdin -v error -y -framerate 30 -start_number $a -i iqd41920/%04d.jpg -i psum.png -frames:v $((b-a)) -filter_complex "[0][1]overlay=format=gbrp,scale=out_color_matrix=bt709:out_range=tv,format=yuv420p" -c:v libx264 -profile:v high -crf 21 -maxrate 9M -bufsize 18M -preset fast -g 60 -colorspace bt709 -color_primaries bt709 -color_trc bt709 iq_$k.mp4) & done; wait
for k in 0 1 2 3; do echo "file iq_$k.mp4"; done > iq.txt
ffmpeg -nostdin -v error -y -f concat -i iq.txt -i ../aud/iqd4.wav -map 0:v -map 1:a -c:v copy -c:a aac -b:a 192k -ar 48000 -movflags +faststart -shortest $M; ls -la $M
ffprobe -v error -show_entries stream=width,height,nb_frames,duration -of csv $M
ffmpeg -nostdin -hide_banner -nostats -i $M -vf "scale=270:-2,blackdetect=d=0.1,freezedetect=n=-60dB:d=0.7" -af "silencedetect=n=-45dB:d=0.6,ebur128=peak=true:framelog=quiet" -f null - 2>&1 | grep -E "silence_|I: |Peak:|black_|freeze_"
ffmpeg -nostdin -v error -y -i $M -vf "fps=1/2.3,scale=230:-2,tile=11x3" -frames:v 1 iqd.jpg
