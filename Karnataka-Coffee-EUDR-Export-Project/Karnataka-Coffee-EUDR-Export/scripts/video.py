import sys,subprocess,textwrap,os; sys.path.insert(0,'/home/claude/build')
from common import *
from PIL import Image, ImageDraw, ImageFont
c0,c1,c2=F['eudr_cost']; b0,b1,b2=F['eudr_be']
QQ={(d['mkt'],d['p'],d['orig']):d for d in R['eu_q']}
ch=lambda m:QQ[(m,'green','India')]['2025']/QQ[(m,'green','India')]['2024']-1
VO=[
("EUDR-Ready or Lose Europe? A market and product-mix model for Karnataka coffee exporters.",8),
(f"The answer in one line: sell more to {top[0]}, {top[1]} and {top[2]}, stay compliant with the EU deforestation rule, and keep shipping green beans, with {F['shift']:.0f} percent shifted to instant for now.",22),
("Three things changed in 2026. On 4 May the EU kept the deforestation rule. In September instant coffee was added, but only from December 2027. In July the US exempted coffee from its 10 percent tariff on India, and the India-EU trade deal is due to be signed on 16 December.",20),
("I tested six markets and two products with official data from Eurostat, UN Comtrade, TradeStat, the EU tariff service and the US tariff schedule, then scored size, price, access and India's foothold.",14),
(f"India sold less green coffee to all three EU markets in 2025: Italy {n0(md[IT]['ind'])} tonnes, Germany {n0(md[DE]['ind'])} and Belgium {n0(md['Belgium|green']['ind'])}.",14),
(f"But Indian beans sell for more than Vietnamese ones: {p1(md[IT]['uv']/md[IT]['vnuv']-1)} more in Italy in 2025, and {p1(F['ytd']['Italy']['prem'])} more in the first nine months of 2026.",14),
(f"This table puts imports, India's share and the score side by side. Russia's figure is a floor, because Russia does not report to Comtrade.",14),
(f"The ranking: {top[0]} first with full data, then {top[1]} and {top[2]}, both provisional because one input was not found. Italy is fifth.",16),
("On duties, India pays 2.6 percent on roasted and 3.1 percent on instant coffee in the EU, while Vietnam pays nothing. The trade deal should remove that gap. In the US, coffee is duty free.",14),
(f"The EU deforestation rule costs about {c1:.0f} euros a tonne at base, between {c0:.0f} and {c2:.0f}. The break-even premium is {b1:.0f} euros. India already earns about {p1(F['prem_w'])}, so go at base, but no-go if costs reach the high case.",18),
(f"Instant coffee earns {abs(F['inst_minus'][1]):.2f} euros less per kilo of beans than green at EU prices. It would pay only above {F['be_uv']:.2f} euros a kilo, so shift nothing for now.",16),
("What would change my mind: a higher EU cost, a US tariff on coffee, or Russian and Japanese duties. These limits are listed in the report.",10)]
assert sum(d for _,d in VO)==180, sum(d for _,d in VO)
os.makedirs('/home/claude/build/vf',exist_ok=True)
subprocess.run(['pdftoppm','-png','-scale-to-x','1707','-scale-to-y','960','/home/claude/build/Coffee_Deck.pdf','/home/claude/build/vf/s'],check=True)
slides=sorted(f for f in os.listdir('/home/claude/build/vf') if f.startswith('s-'))
assert len(slides)==12
font=ImageFont.truetype('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',27)
def wrap(text,maxw):
    words=text.split(); lines=[]; cur=''
    for w in words:
        t=(cur+' '+w).strip()
        if font.getlength(t)<=maxw: cur=t
        else: lines.append(cur); cur=w
    lines.append(cur); return lines
lst=[]
for i,(txt,dur) in enumerate(VO):
    im=Image.open(f'/home/claude/build/vf/{slides[i]}').convert('RGB'); can=Image.new('RGB',(1920,1080),(0x1F,0x38,0x64))
    can.paste(im,(106,0)); d=ImageDraw.Draw(can); d.rectangle([0,960,1920,1080],fill=(0x1F,0x38,0x64))
    lines=wrap(txt,1800); assert len(lines)<=3,(i,len(lines))
    y=960+(120-len(lines)*34)//2
    for ln in lines: d.text((60,y),ln,font=font,fill=(255,255,255)); y+=34
    p=f'/home/claude/build/vf/f{i:02d}.png'; can.save(p); lst.append((p,dur))
with open('/home/claude/build/vf/list.txt','w') as f:
    for p,dur in lst: f.write(f"file '{p}'\nduration {dur}\n")
    f.write(f"file '{lst[-1][0]}'\n")
subprocess.run(['ffmpeg','-y','-loglevel','error','-f','concat','-safe','0','-i','/home/claude/build/vf/list.txt','-f','lavfi','-i','anullsrc=r=44100:cl=mono','-vf','fps=24,format=yuv420p','-c:v','libx264','-c:a','aac','-t','180','-shortest','/mnt/user-data/outputs/Coffee_Explainer_3min.mp4'],check=True)
open('/mnt/user-data/outputs/Coffee_Explainer_VoiceOver_Script.txt','w').write('\n\n'.join(f'[{sum(d for _,d in VO[:i]):3d}s-{sum(d for _,d in VO[:i+1]):3d}s] Slide {i+1}\n{t}' for i,(t,d) in enumerate(VO)))
print('done')
