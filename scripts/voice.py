"""Add a synthetic voice-over (flite via ffmpeg) to the 3-minute explainer, timed to each caption segment."""
import re, subprocess, json, os
src = open("/home/claude/work/video.py").read()
ns = {}
exec(src.split("os.makedirs")[0], ns)          # loads N and SEG exactly as the video uses them
SEG = ns["SEG"]
def speakable(t):
    t = re.sub(r"(\d),(\d)", r"\1\2", t)        # 13,125 -> 13125
    t = t.replace("Year-1", "Year one").replace("10-year", "ten year").replace("IRR", "I R R").replace("NOI", "N O I")
    t = t.replace("REIT's", "reet's").replace("REIT", "reet").replace("RBI", "R B I").replace("GitHub", "git hub")
    t = t.replace("—", ",").replace("–", " to ").replace("Bengaluru", "Bengalooru")
    t = re.sub(r"(\d+)\.(\d+)", lambda m: f"{m.group(1)} point {' '.join(m.group(2))}", t)
    return t.replace("'", "").replace(":", " ").replace("%", " percent")
os.makedirs("/tmp/vo", exist_ok=True)
parts, log = [], []
for i, (a, b, sec, sl, txt) in enumerate(SEG):
    raw = f"/tmp/vo/r{i:02d}.wav"; out = f"/tmp/vo/s{i:02d}.wav"
    txtfile = f"/tmp/vo/t{i:02d}.txt"; open(txtfile, "w").write(speakable(txt))
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "lavfi", "-i", f"flite=textfile={txtfile}:voice=slt",
                    "-ar", "44100", "-ac", "2", raw], check=True)
    dur = float(subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", raw], capture_output=True, text=True).stdout)
    slot = b - a; room = slot - 0.6
    tempo = max(1.0, dur / room) if dur > room else 1.0
    filt = (f"atempo={tempo:.3f}," if tempo > 1 else "") + f"adelay=300|300,apad,atrim=0:{slot}"
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", raw, "-af", filt, "-ar", "44100", "-ac", "2", out], check=True)
    parts.append(out); log.append((sec, a, b, round(dur, 1), round(tempo, 2)))
open("/tmp/vo/list.txt", "w").write("".join(f"file '{p}'\n" for p in parts))
subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", "/tmp/vo/list.txt", "-c", "pcm_s16le", "/tmp/vo/voice.wav"], check=True)
V = "/home/claude/work/out/Ecoworld_Explainer_3min.mp4"; tmp = "/tmp/vo/with_voice.mp4"
subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", V, "-i", "/tmp/vo/voice.wav", "-map", "0:v", "-map", "1:a",
                "-c:v", "copy", "-af", "loudnorm=I=-16:TP=-1.5:LRA=11", "-c:a", "aac", "-b:a", "160k", "-t", "180", tmp], check=True)
os.replace(tmp, V)
for l in log: print(l)
