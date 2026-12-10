import json, os, subprocess, textwrap, numpy as np, soundfile as sf
from PIL import Image, ImageDraw, ImageFont
import matplotlib
from kokoro_onnx import Kokoro
FD=os.path.join(matplotlib.get_data_path(),"fonts","ttf")
def F(sz,b=False): return ImageFont.truetype(os.path.join(FD,"DejaVuSans-Bold.ttf" if b else "DejaVuSans.ttf"),sz)
NAVY=(31,58,95); TEAL=(27,138,143); RED=(181,71,58); GREY=(107,117,128); LG=(238,242,246); WHITE=(255,255,255); BLK=(34,34,34)
CH="/home/claude/build/ch/"; W,H=1920,1080
N=json.load(open("/home/claude/build/nums.json"))
SCENES=[
 dict(tag="",title="",kind="title",bul=[],src="",lines=[
  ("From 2026, every tonne of Indian steel entering Europe carries a carbon bill.",None),
  ("On the EU's default values it is about €262 a tonne this year.","On the EU's default values it is about two hundred sixty-two euros a tonne this year."),
  ("On verified data, about €84.","On verified data, about eighty-four."),
  ("The difference is one number in a spreadsheet.",None)]),
 dict(tag="WHAT",title="CBAM puts a carbon price on every tonne of imported steel",kind="formula",bul=[],src="Regulation (EU) 2023/956; Implementing Regulation (EU) 2025/2620 (Equation 6)",lines=[
  ("CBAM is the EU's carbon border charge.",None),
  ("I modelled hot-rolled steel, customs code 7208, exported from India.","I modelled hot-rolled steel, customs code seven two zero eight, exported from India."),
  ("The importer buys certificates for the emissions in each tonne, minus a shrinking free allowance for European producers.",None),
  ("My two questions: what discount should a German buyer get in 2027, and is verifying emissions worth paying for?","My two questions: what discount should a German buyer get in twenty twenty-seven, and is verifying emissions worth paying for?")]),
 dict(tag="WHY",title="Without verified data, India's default is almost double what the mills emit",img="exposure.png",bul=["EU default: 4.28 tCO2/t","Mark-up: +10% (2026), +20% (2027), +30% (2028+)","Reported mills: 2.18 to 3.20","Certificates on sale 1 Feb 2027; surrender by 30 Sep 2027"],src="Annex I of Implementing Regulation (EU) 2026/1740; company BRSR and sustainability reports",lines=[
  ("The definitive phase began on 1 January 2026.","The definitive phase began on the first of January, twenty twenty-six."),
  ("Certificates for 2026 imports go on sale in February 2027 and are surrendered by 30 September.","Certificates for twenty twenty-six imports go on sale in February twenty twenty-seven, and are surrendered by the thirtieth of September."),
  ("Without verified data, the EU uses India's default of 4.28 tonnes of CO2 per tonne of steel,","Without verified data, the EU uses India's default of four point two eight tonnes of C O two per tonne of steel,"),
  ("plus a mark-up of 10% now, 20% in 2027 and 30% from 2028.","plus a mark-up of ten percent now, twenty percent in twenty twenty-seven, and thirty percent from twenty twenty-eight."),
  ("Indian mills report between 2.18 and 3.2.","Indian mills report between two point one eight and three point two.")]),
 dict(tag="HOW",title="2027: about €326 per tonne on defaults, about €95 on verified data",img="cost.png",bul=["Certificates = embedded emissions minus free-allocation deduction","Cost = certificates x price","2026 price €77.65; 2027+ scenario €85"],src="CBAM_Calculator.xlsx, tab 3; Commission certificate prices (Q1 75.36, Q2 75.28, Q3 82.32)",lines=[
  ("I took the legal parameters from the EU regulations and the Commission's certificate prices.",None),
  ("Certificates equal embedded emissions minus a free-allocation deduction, times the price.",None),
  ("In 2027, default values cost about €326 a tonne.","In twenty twenty-seven, default values cost about three hundred twenty-six euros a tonne."),
  ("Verified data costs about €95.","Verified data costs about ninety-five.")]),
 dict(tag="HOW",title="The 15-22% price-cut headline fits verified exporters, not defaults",img="pct.png",bul=["2027 default: 49% of price","2027 verified: 14% of price","Unit value €665/t (Indian HRC, Nov 2026)"],src="CBAM_Calculator.xlsx; GTRI via Business Standard (31 Dec 2025); Eurometal",lines=[
  ("Against a €665 coil price, that is 49% on default values and 14% on verified data.","Against a six hundred sixty-five euro coil price, that is forty-nine percent on default values, and fourteen percent on verified data."),
  ("So the headline that exporters must cut prices 15 to 22% matches exporters who verify, not those stuck on defaults.","So the headline that exporters must cut prices fifteen to twenty-two percent matches exporters who verify, not those stuck on defaults.")]),
 dict(tag="HOW",title="A 50/50 split on verified data is a 7% discount",img="passthrough.png",bul=["Offer about 7% (about €48/t)","Walk-away: 14%","Default values would need 25%"],src="CBAM_Calculator.xlsx, tab 4",lines=[
  ("A 50/50 split on verified data means a 7% discount, about €48 a tonne.","A fifty-fifty split on verified data means a seven percent discount, about forty-eight euros a tonne."),
  ("The same split on default values would mean about 25%.","The same split on default values would mean about twenty-five percent."),
  ("I recommend a price-linked cost-sharing clause, with a cap per tonne.",None),
  ("And a review if the carbon price moves more than 25%.","And a review if the carbon price moves more than twenty-five percent.")]),
 dict(tag="HOW",title="Verification pays back above about 108 tonnes a year",img="breakeven.png",bul=["Saving €231/t in 2027","Assumed fee €25,000 a year","Worst case in grid: 614 t/yr"],src="CBAM_Calculator.xlsx, tabs 4 and 5; fee is a market estimate (CBAMGuide)",lines=[
  ("Verification saves €231 a tonne in 2027.","Verification saves two hundred thirty-one euros a tonne in twenty twenty-seven."),
  ("Against an assumed €25,000 annual fee, it pays back above about 108 tonnes a year.","Against an assumed twenty-five thousand euro annual fee, it pays back above about one hundred eight tonnes a year.")]),
 dict(tag="WHERE",title="Where the data comes from, and who really buys",img="dest.png",bul=["Rules: EU regulations (read directly)","Prices: European Commission","Trade: Eurostat","Germany took about 40 t in 2025"],src="EU Trade Explorer / Eurostat Comext; OJ L 2026/1740, 2025/2620; Decision (EU) 2026/1862",lines=[
  ("Where does the data come from?",None),
  ("The default value, benchmark and correction factor come straight from EU regulations.",None),
  ("Prices come from the European Commission, and trade volumes from Eurostat.",None),
  ("Italy, Belgium, Spain and Denmark take almost all of India's hot-rolled steel.",None),
  ("Germany takes almost none, so the German buyer is a scenario.",None)]),
 dict(tag="RECOMMENDATION",title="Verify, then offer about 7% through a cost-sharing clause",kind="close",bul=[],src="Caveats: emissions figure is a proxy; carbon prices after 2026 are scenarios; verifier fee is an estimate",lines=[
  ("The caveats: the emissions figure is a proxy, later carbon prices are scenarios, and the verifier fee is an estimate.",None),
  ("My recommendation: verify, and offer about 7% through a price-linked cost-sharing clause.","My recommendation: verify, and offer about seven percent through a price-linked cost-sharing clause."),
  ("Thank you.",None)])]

def wrap(d,text,font,maxw):
    words=text.split(); lines=[]; cur=""
    for w in words:
        t=(cur+" "+w).strip()
        if d.textlength(t,font=font)<=maxw: cur=t
        else: lines.append(cur); cur=w
    if cur: lines.append(cur)
    return lines
def base(sc):
    im=Image.new("RGB",(W,H),WHITE); d=ImageDraw.Draw(im)
    k=sc.get("kind")
    if k=="title":
        d.rectangle([0,0,W,H],fill=NAVY)
        d.text((120,90),"What will CBAM really cost a",font=F(70,True),fill=WHITE)
        d.text((120,175),"Karnataka steel exporter?",font=F(70,True),fill=WHITE)
        d.text((120,280),"and what discount should it offer a German buyer?",font=F(44),fill=(200,215,230))
        d.rounded_rectangle([120,400,900,760],20,fill=(46,77,120)); d.rounded_rectangle([1020,400,1800,760],20,fill=(46,77,120))
        d.text((200,420),"Default values",font=F(40),fill=(255,200,190)); d.text((200,500),f"€{N['cost_d'][0]:.0f}",font=F(150,True),fill=WHITE); d.text((200,700),"per tonne, 2026",font=F(34),fill=(200,215,230))
        d.text((1100,420),"Verified data",font=F(40),fill=(170,235,235)); d.text((1100,500),f"€{N['cost_v'][0]:.0f}",font=F(150,True),fill=WHITE); d.text((1100,700),"per tonne, 2026",font=F(34),fill=(200,215,230))
        d.text((120,830),"Hot-rolled steel (CN 7208), India to EU  |  Project 1  |  Data as of 8 December 2026",font=F(30),fill=(184,196,210))
        return im
    d.rectangle([0,0,W,14],fill=NAVY)
    if sc["tag"]:
        tw=d.textlength(sc["tag"],font=F(28,True)); d.rounded_rectangle([70,48,70+tw+44,100],12,fill=TEAL); d.text((92,57),sc["tag"],font=F(28,True),fill=WHITE)
    for i,l in enumerate(wrap(d,sc["title"],F(50,True),1760)[:2]): d.text((70,118+i*60),l,font=F(50,True),fill=NAVY)
    if k=="formula":
        boxes=[("Embedded\nemissions",RED),("Free-allocation\ndeduction",TEAL),("Certificates\nper tonne",NAVY),("Certificate\nprice",GREY),("CBAM cost\nper tonne",NAVY)]
        ops=["minus","equals","times","equals"]
        x=70; y=330
        # layout: E - F = C ; C x P = Cost
        pos=[(70,y),(560,y),(1050,y)]
        d.rounded_rectangle([70,y,420,y+220],20,fill=RED); d.rounded_rectangle([560,y,910,y+220],20,fill=TEAL); d.rounded_rectangle([1050,y,1400,y+220],20,fill=NAVY)
        for (bx,t) in [(70,"Embedded\nemissions"),(560,"Free-allocation\ndeduction"),(1050,"Certificates\nper tonne")]:
            for i,l in enumerate(t.split("\n")): d.text((bx+175-d.textlength(l,font=F(38,True))/2,y+55+i*55),l,font=F(38,True),fill=WHITE)
        d.text((455,y+75),"-",font=F(90,True),fill=GREY); d.text((945,y+75),"=",font=F(90,True),fill=GREY)
        y2=640
        d.rounded_rectangle([70,y2,420,y2+200],20,fill=NAVY); d.rounded_rectangle([560,y2,910,y2+200],20,fill=GREY); d.rounded_rectangle([1050,y2,1400,y2+200],20,fill=TEAL)
        for (bx,t) in [(70,"Certificates\nper tonne"),(560,"Certificate\nprice (€/t CO2)"),(1050,"CBAM cost\nper tonne")]:
            for i,l in enumerate(t.split("\n")): d.text((bx+175-d.textlength(l,font=F(36,True))/2,y2+50+i*55),l,font=F(36,True),fill=WHITE)
        d.text((455,y2+60),"x",font=F(90,True),fill=GREY); d.text((945,y2+60),"=",font=F(90,True),fill=GREY)
        for i,l in enumerate(["Default: 4.28 + mark-up","or verified (proxy 2.42)"]): d.text((1440,340+i*42),l,font=F(28),fill=BLK)
        for i,l in enumerate(["Benchmark 1.370 x","CBAM factor x CSCF 1.00"]): d.text((1440,440+i*42),l,font=F(28),fill=BLK)
        d.text((1440,660),"2026 price: €77.65",font=F(28),fill=BLK); d.text((1440,702),"2027+: scenario €85",font=F(28),fill=BLK)
    elif k=="close":
        cards=[("VERIFY","Saves €231 per tonne in 2027",TEAL),("OFFER ABOUT 7%","about €48/t, 50/50 clause",NAVY),("BREAKEVEN","about 108 tonnes a year",RED)]
        for i,(a,b,c) in enumerate(cards):
            x=70+i*600; d.rounded_rectangle([x,300,x+560,640],24,fill=c)
            d.text((x+40,350),a,font=F(46,True),fill=WHITE)
            for j,l in enumerate(wrap(d,b,F(38),480)): d.text((x+40,450+j*55),l,font=F(38),fill=WHITE)
        for j,l in enumerate(wrap(d,"Clause: seller supplies verified data; cost shared 50/50 at the Commission's weekly certificate price; cap per tonne; review if the price moves more than 25%.",F(32),1760)): d.text((70,700+j*46),l,font=F(32),fill=BLK)
    else:
        img=Image.open(CH+sc["img"]).convert("RGB"); wi=1150; hi=int(img.height*wi/img.width); img=img.resize((wi,hi),Image.LANCZOS)
        im.paste(img,(70,260))
        y=270
        for b in sc["bul"]:
            ls=wrap(d,b,F(36),520)
            d.ellipse([1290,y+14,1306,y+30],fill=TEAL)
            for l in ls: d.text((1325,y),l,font=F(36),fill=BLK); y+=48
            y+=22
    d.text((70,1050),"Source: "+sc["src"],font=F(22),fill=GREY)
    return im
def with_caption(im,cap):
    im=im.copy(); d=ImageDraw.Draw(im); ov=Image.new("RGBA",(W,150),(31,58,95,235)); im.paste(ov,(0,880),ov)
    d=ImageDraw.Draw(im); ls=wrap(d,cap,F(36),1740)[:2]; y=880+75-len(ls)*26
    for l in ls: d.text(((W-d.textlength(l,font=F(36)))/2,y),l,font=F(36),fill=WHITE); y+=52
    return im

k=Kokoro("/home/claude/tts/kokoro.onnx","/home/claude/tts/voices.bin")
os.makedirs("frames",exist_ok=True)
SR=24000; audio=[]; clips=[]; t=0.0; srt=[]; script_lines=[]
def ts(x):
    h=int(x//3600); m=int(x%3600//60); s=x%60; return f"{h:02d}:{m:02d}:{s:06.3f}".replace(".",",")
fi=0
for si,sc in enumerate(SCENES):
    b=base(sc)
    script_lines.append(f"[{sc['tag'] or 'HOOK'}]")
    for li,(cap,tts) in enumerate(sc["lines"]):
        a,sr=k.create(tts or cap,voice="af_heart",speed=1.0,lang="en-us"); assert sr==SR
        pad=int(SR*(0.7 if li==len(sc["lines"])-1 else 0.3)); a=np.concatenate([a,np.zeros(pad,dtype=a.dtype)])
        dur=len(a)/SR; fn=f"frames/f{fi:03d}.png"; with_caption(b,cap).save(fn); fi+=1
        clips.append((fn,dur)); audio.append(a); srt.append((t,t+dur-pad/SR,cap)); script_lines.append(cap); t+=dur
    script_lines.append("")
print("total seconds",round(t,1))
sf.write("narration.wav",np.concatenate(audio),SR)
with open("list.txt","w") as f:
    for fn,dur in clips: f.write(f"file '{fn}'\nduration {dur:.3f}\n")
    f.write(f"file '{clips[-1][0]}'\n")
with open("captions.srt","w",encoding="utf-8") as f:
    for i,(a,b2,c) in enumerate(srt,1): f.write(f"{i}\n{ts(a)} --> {ts(b2)}\n{c}\n\n")
open("voiceover.txt","w",encoding="utf-8").write("\n".join(script_lines))
subprocess.run(["ffmpeg","-y","-f","concat","-safe","0","-i","list.txt","-i","narration.wav","-vf","fps=30,format=yuv420p","-c:v","libx264","-preset","medium","-crf","20","-c:a","aac","-b:a","160k","-shortest","CBAM_Explainer_Video.mp4"],check=True,capture_output=True)
print("video ok")
