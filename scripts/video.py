"""3-minute explainer: slide visuals + burned-in voice-over captions (silent; record narration over it)."""
import json, subprocess, textwrap, os
from PIL import Image, ImageDraw, ImageFont
N = json.load(open("/home/claude/work/numbers.json"))
W = round(N["walk"]); WR = round(N["walk_rate"])
F = ImageFont.truetype("/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf", 35)
FB = ImageFont.truetype("/usr/share/fonts/truetype/crosextra/Carlito-Bold.ttf", 30)
# (start, end, section, slide number, voice-over text)
SEG = [
 (0, 15, "HOOK", 1, "Brookfield paid 13,125 crore rupees for one Bengaluru office campus. Then the RBI raised rates. Was the price still right? I rebuilt the deal from public filings to find out."),
 (15, 30, "WHAT", 3, "The asset is Ecoworld: 48 acres and about 7.7 million square feet of offices on the Outer Ring Road, 94.6 percent let, at about 104 rupees per square foot per month."),
 (30, 45, "WHAT", 4, "Brookfield India REIT bought it from a Brookfield affiliate. My question: at today's rates, would an investment committee approve this price — and what is the most it should pay?"),
 (45, 63, "WHY", 5, "On 7 October the RBI raised the repo rate to 5.50 percent. The 10-year government bond now yields about 7.3 percent — up 74 basis points since the price was set."),
 (63, 80, "WHY", 5, "The valuer's cap rate is 7.75 percent, only 47 basis points above that risk-free rate. When safe bonds pay more, the same building is worth less. That is why committees care."),
 (80, 97, "HOW", 7, f"I took every input from the REIT's valuation reports and the RBI. Area times occupancy times rent gives {N['gross1']:,.0f} crore of gross rent; after downtime, parking income and costs, Year-1 NOI is {N['noi1']:,.0f} crore — a {N['ey']*100:.2f} percent entry yield."),
 (97, 114, "HOW", 8, "Then a 10-year cash flow: rents step up 15 percent every three years, expiring leases reset to market rent after six months, and the campus is sold in Year 10 at the valuer's 7.75 percent cap rate."),
 (114, 131, "HOW", 9, f"Result: a base-case unlevered IRR of {N['irr']*100:.2f} percent against an 11.50 percent hurdle. The Bear case earns {N['scen_tbl']['Bear'][0]*100:.1f} percent. Only the Bull case clears its hurdle, by {N['scen_tbl']['Bull'][2]:.0f} basis points."),
 (131, 150, "HOW", 10, f"The sensitivity grid shows no mix of exit cap and rent growth in range reaches the hurdle. Rent growth is the deciding assumption: it would need about {N['flip_g']*100:.1f} percent a year for ten years. Assumption-labelled throughout."),
 (150, 165, "WHERE", 12, "The data comes from Brookfield's valuation reports, the RBI and broker research. This is the analysis REIT committees, private-equity funds and capital-markets teams run before they bid."),
 (165, 180, "WHERE", 12, f"My verdict: do not approve at 13,125 crore. My walk-away price is about {W:,} crore — or {WR:,} crore if the hurdle rises with bond yields. The model and memo are on my GitHub and LinkedIn."),
]
os.makedirs("/tmp/vid", exist_ok=True)
lst = []
for i, (a, b, sec, sl, txt) in enumerate(SEG):
    im = Image.new("RGB", (1920, 1080), (15, 25, 50))
    sl_im = Image.open(f"/tmp/deck/hd-{sl:02d}.png").convert("RGB").resize((1472, 828))
    im.paste(sl_im, (224, 12))
    d = ImageDraw.Draw(im)
    lines = textwrap.wrap(txt, 92)
    d.text((80, 852), f"{sec}  ·  {a//60}:{a%60:02d}–{b//60}:{b%60:02d}", font=FB, fill=(159, 216, 217))
    for j, l in enumerate(lines):
        d.text((80, 892 + 44 * j), l, font=F, fill=(255, 255, 255))
    fn = f"/tmp/vid/f{i:02d}.png"; im.save(fn)
    lst.append(f"file '{fn}'\nduration {b-a}\n")
lst.append(f"file '/tmp/vid/f{len(SEG)-1:02d}.png'\n")
open("/tmp/vid/list.txt", "w").write("".join(lst))
subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", "/tmp/vid/list.txt",
                "-f", "lavfi", "-i", "anullsrc=r=44100:cl=stereo", "-shortest", "-t", "180",
                "-vf", "fps=25,format=yuv420p", "-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-c:a", "aac",
                "/home/claude/work/out/Ecoworld_Explainer_3min.mp4"], check=True)
# script file
md = ["# Ecoworld explainer — 3-minute voice-over script and storyboard\n",
      "The MP4 has the visuals and on-screen captions with a silent audio track. Record the voice-over below over it "
      "(PowerPoint ▸ Record Slide Show, Canva, or any video editor). Timings match the video.\n",
      "| Time | Section | On screen (slide) | Voice-over (word for word) |", "|---|---|---|---|"]
names = {1: "Title + verdict", 3: "Asset overview", 4: "Transaction overview", 5: "Rates chart: repo, G-sec, cap rate", 7: "NOI build waterfall",
         8: "10-year NOI chart + TV table", 9: "Bear/Base/Bull table", 10: "Sensitivity heat map (label: 'assumption')", 12: "Recommendation + sources"}
for a, b, sec, sl, txt in SEG:
    md.append(f"| {a//60}:{a%60:02d}–{b//60}:{b%60:02d} | {sec} | Slide {sl}: {names[sl]} | {txt} |")
md.append(f"\nWord count: {sum(len(t.split()) for *_, t in SEG)} words ≈ 3 minutes at ~150 words per minute.\n")
open("/home/claude/work/out/Ecoworld_Video_Script.md", "w").write("\n".join(md))
print("video ok")
