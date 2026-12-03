from pathlib import Path
import wave, subprocess, shutil, json, sys
root=Path(__file__).resolve().parents[1]
qa=root/(sys.argv[1] if len(sys.argv)>1 else 'docs/qa/video-fixed')
rows=[]
for line in (qa/'stages.tsv').read_text(encoding='utf-8-sig').splitlines():
 a,b,title,speech,file=line.split('\t');rows.append((int(a),int(b),title,speech,Path(file)))
assert len(rows)==13, f'Incomplete capture: {len(rows)} stages'
assert not (qa/'error.txt').exists()
with wave.open(str(rows[0][4])) as first:
 rate=first.getframerate();channels=first.getnchannels();width=first.getsampwidth()
audio=bytearray(int(rows[-1][1]/2*rate)*channels*width)
for start,end,title,speech,file in rows:
 with wave.open(str(file)) as w:
  assert w.getframerate()==rate and w.getnchannels()==channels and w.getsampwidth()==width
  data=w.readframes(w.getnframes())
 offset=int(start/2*rate)*channels*width
 assert offset+len(data)<=len(audio)
 audio[offset:offset+len(data)]=data
with wave.open(str(qa/'narration.wav'),'wb') as w:
 w.setparams((channels,width,rate,0,'NONE','not compressed'));w.writeframes(audio)
output=root/'docs/Защита/Сберегатель — демонстрация.mp4'
subprocess.run([shutil.which('ffmpeg'),'-hide_banner','-loglevel','warning','-y','-framerate','2','-i',str(qa/'frame-%05d.png'),'-i',str(qa/'narration.wav'),'-c:v','libx264','-preset','medium','-crf','20','-vf','fps=20,format=yuv420p','-c:a','aac','-b:a','96k','-movflags','+faststart','-shortest',str(output)],check=True)
duration=rows[-1][1]/2
assert duration<=300 and duration+160<=420
(qa/'metadata.json').write_text(json.dumps({'seconds':duration,'total_defense_seconds':duration+160,'stages':len(rows),'video':str(output)},ensure_ascii=False,indent=2),encoding='utf-8')
print(f'Encoded {duration}s video with Russian synthesized narration. Total defense {duration+160}s.')
