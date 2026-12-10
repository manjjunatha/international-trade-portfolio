import json
from PIL import Image, ImageDraw, ImageFont
V=json.load(open('/home/claude/vals.json')); RB=json.load(open('/home/claude/robust.json')); NRB=len(RB); NHEAD0=sum(1 for r in RB if r['headline']==0); K=V['kpi']; g=V['grid']
pct=lambda x,d=1: f"{x*100:.{d}f}%"
VO=[
 (2,f"India makes very few lithium-ion cells, so a Bengaluru pack-maker buys them abroad, mostly from China. The question: should it buy less from China? Short answer from the model: no bulk shift on cost grounds. Pre-qualify a second source instead."),
 (3,f"Official TradeStat data: India imported {V['ts_total'][3]/1000:.1f} billion dollars of lithium-ion accumulators in 2025-26, up {K['growth']['fy26']*100:.0f} percent. China supplied {pct(K['china']['fy26'],0)} of the value, and {pct(K['china']['ytd26'],0)} in April to September 2026."),
 (5,f"The duty is not 20 percent. Cells bought to make batteries pay {pct(V['dutylines']['cell'],0)} until March 2028. Japanese and Korean-origin goods pay zero under their trade agreements. ASEAN pays 6 percent, which is higher than 5. The EU rate was not found."),
 (6,f"Landed cost is price, freight, insurance, duty and clearance. Alternatives land between {min(x['idxA'] for x in V['landed'] if x['o']!='China')-100:.0f} and {max(x['idxA'] for x in V['landed'])-100:.0f} percent above China, even with Japan and Korea at zero duty. Price gaps are my assumptions, anchored to BloombergNEF."),
 (7,f"Ranking each origin on cost, safety, duty and scale puts {max(V['score'],key=lambda s:s['score'])['o']} first and China second. South Korea and Japan are the two alternatives to pre-qualify."),
 (8,f"Now the maths. At base assumptions, moving 20 percent of volume costs about {-g['A|Base']['net'][1]:.1f} dollars per kilowatt-hour more than the disruption it avoids. Even a certain 60-day China stop does not change that."),
 (10,f"What would change the call: alternatives landing within about {pct(V['dec_sunkprem'],0)} of China, instead of {pct(V['dec_altprem'],0)}, or an outage costing about {V['dec_revM']:,.0f} dollars per lost kilowatt-hour. The concession ending, alone, is not enough, and the answer held in {NHEAD0} of {NRB} price-case runs."),
 (11,"What I could not verify: the EU duty rate, the Japan and Korea rates against the Gazette, later amendments to the ASEAN table, and the DGTR portal. Prices by origin, outage odds and losses are assumptions with ranges."),
 (12,"Next steps: qualify one non-China origin, confirm the Japan and Korea rates, find the EU rate, and watch the March 2028 sunset. Full sources are in the workbook."),
]
open('/mnt/user-data/outputs/LiIon_Voiceover_Script.txt','w').write("VOICE-OVER SCRIPT (3:00). No text-to-speech was available in the build environment, so the video is silent with these lines as captions. Record this script over LiIon_Explainer_Video.mp4.\n\n"+"\n\n".join(f"[{i*20//60}:{i*20%60:02d}] {t}" for i,(s,t) in enumerate(VO)))
font=ImageFont.truetype('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',21)
def wrap(t,w):
    out=[];cur=''
    for word in t.split():
        if font.getlength(cur+' '+word)>w and cur: out.append(cur);cur=word
        else: cur=(cur+' '+word).strip()
    return out+[cur]
lst=[]
for i,(sl,c) in enumerate(VO):
    im=Image.open(f'/home/claude/render/deck-{sl:02d}.png').convert('RGB').resize((1066,600))
    cv=Image.new('RGB',(1280,720),(31,41,51)); cv.paste(im,(107,0))
    d=ImageDraw.Draw(cv); lines=wrap(c,1200); assert len(lines)<=3,(sl,len(lines))
    y=612
    for ln in lines: d.text((40,y),ln,font=font,fill=(255,255,255)); y+=30
    assert y<=720
    cv.save(f'/home/claude/vid/f{i:02d}.png'); lst.append(f'/home/claude/vid/f{i:02d}.png')
open('/home/claude/vid/list.txt','w').write(''.join(f"file '{p}'\nduration 20\n" for p in lst)+f"file '{lst[-1]}'\n")
print('frames ok')
