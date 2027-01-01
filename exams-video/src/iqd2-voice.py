import sys,torch,soundfile as sf,os;torch.set_num_threads(4)
from voxcpm import VoxCPM
L=dict(q1="مَن هي اللؤلؤة؟",n="ليست رقمًا في نتيجة.",t1="هي التي اجتهدت، فأضاءت.",t2="هي التي تعثّرت، ثمّ نهضت.",t3="هي التي ساعدت صديقتها، فأضاءتا معًا.",t4="هي التي سألت، ولم تخجل.",t5="هي التي تحسّنت، خطوةً خطوة.",a1="كلّكنّ لآلئ وفرائد.",a2="مئتان وأربع وعشرون لؤلؤة، ومئتان وعشرون فريدة.",x="ولو غابت حبّة واحدة، خفت بريق العقد كلّه.",m1="مهما كانت نتائجكنّ، أنتنّ لآلئ وفرائد أمّ مالك.",e1="أربعمئة وأربع وأربعون طالبة، في عقد واحد.",g="بارك الله جهودكنّ، صغيرات أمّ مالك.",f="نفخر بكنّ.")
P='مهما كانت نتائجُكنّ، أنتنّ لآلئُ وفرائدُ أمّ مالك. ونحنُ على يقينٍ تامّ، بأنّ القادمَ أجملُ وأفضل.'
m=VoxCPM('tts/vox',enable_denoiser=False,optimize=False,device='cpu');sr=m.tts_model.sample_rate;os.makedirs('tts/p',exist_ok=True)
only=sys.argv[2].split(',') if len(sys.argv)>2 else L
for s in map(int,sys.argv[1].split(',')):
    for k in only:
        f=f'tts/p/{k}_{s}.wav'
        if os.path.exists(f):continue
        torch.manual_seed(s*100+7);w=m.generate(text=L[k],prompt_wav_path='tts/d_0.wav',prompt_text=P,reference_wav_path='tts/d_0.wav',cfg_value=2.0,inference_timesteps=10,max_len=120);sf.write(f,w,sr);print(k,s,round(len(w)/sr,2),flush=True)
