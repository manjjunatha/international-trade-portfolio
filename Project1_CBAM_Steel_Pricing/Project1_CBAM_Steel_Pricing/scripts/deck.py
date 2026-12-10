import json
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
N=json.load(open("nums.json")); Y=N["years"]
NAVY=RGBColor(0x1F,0x3A,0x5F); TEAL=RGBColor(0x1B,0x8A,0x8F); GREY=RGBColor(0x6B,0x75,0x80); LG=RGBColor(0xEE,0xF2,0xF6); RED=RGBColor(0xB5,0x47,0x3A); WHITE=RGBColor(255,255,255); BLK=RGBColor(0x22,0x22,0x22)
prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
blank=prs.slide_layouts[6]
def e(x,n=0): return f"€{x:,.{n}f}"
def pct(x,n=0): return f"{x*100:.{n}f}%"
def tb(sl,x,y,w,h,text,size=14,bold=False,color=BLK,align=PP_ALIGN.LEFT,anchor=MSO_ANCHOR.TOP,font="Arial"):
    s=sl.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=s.text_frame; tf.word_wrap=True; tf.vertical_anchor=anchor
    tf.margin_left=tf.margin_right=Inches(0.05); tf.margin_top=tf.margin_bottom=Inches(0.03)
    lines=text if isinstance(text,list) else [text]
    for i,t in enumerate(lines):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.alignment=align
        r=p.add_run(); r.text=t; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=color; r.font.name=font
        p.space_after=Pt(4)
    return s
def rect(sl,x,y,w,h,fill,line=None,shape=MSO_SHAPE.RECTANGLE):
    s=sl.shapes.add_shape(shape,Inches(x),Inches(y),Inches(w),Inches(h)); s.fill.solid(); s.fill.fore_color.rgb=fill
    if line: s.line.color.rgb=line
    else: s.line.fill.background()
    s.shadow.inherit=False; return s
def slide(title,src=None,num=[1]):
    num[0]+=1; sl=prs.slides.add_slide(blank)
    rect(sl,0,0,13.333,0.12,NAVY)
    tb(sl,0.5,0.3,12.3,1.0,title,size=24,bold=True,color=NAVY,anchor=MSO_ANCHOR.MIDDLE)
    if src: tb(sl,0.5,6.88,11.6,0.45,"Source: "+src,size=9,color=GREY)
    tb(sl,12.2,6.95,0.7,0.3,str(num[0]),size=10,color=GREY,align=PP_ALIGN.RIGHT)
    return sl
def card(sl,x,y,w,h,big,small,fill=LG,bigc=NAVY):
    rect(sl,x,y,w,h,fill); tb(sl,x+0.1,y+0.15,w-0.2,h*0.5,big,size=30,bold=True,color=bigc,align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
    tb(sl,x+0.15,y+h*0.58,w-0.3,h*0.4,small,size=12,color=BLK,align=PP_ALIGN.CENTER)
def style_chart(ch,legend=True,size=11):
    ch.font.size=Pt(size); ch.font.name="Arial"; ch.has_legend=legend
    if legend: ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False
def table(sl,x,y,w,h,data,colw=None,size=12):
    t=sl.shapes.add_table(len(data),len(data[0]),Inches(x),Inches(y),Inches(w),Inches(h)).table
    for r,row in enumerate(data):
        for c,v in enumerate(row):
            cell=t.cell(r,c); cell.text=str(v); p=cell.text_frame.paragraphs[0]; p.font.size=Pt(size); p.font.name="Arial"
            cell.vertical_anchor=MSO_ANCHOR.MIDDLE
            if r==0: cell.fill.solid(); cell.fill.fore_color.rgb=NAVY; p.font.color.rgb=WHITE; p.font.bold=True
            else: cell.fill.solid(); cell.fill.fore_color.rgb=LG if r%2 else WHITE; p.font.color.rgb=BLK
            if c>0: p.alignment=PP_ALIGN.CENTER
    if colw:
        for i,cw in enumerate(colw): t.columns[i].width=Inches(cw)
    return t
c27d,c27v=N["cost_d"][1],N["cost_v"][1]

# 1 Title
sl=prs.slides.add_slide(blank); rect(sl,0,0,13.333,7.5,NAVY); rect(sl,0.6,3.55,1.2,0.06,TEAL)
tb(sl,0.6,1.1,12,1.9,"What will CBAM really cost a Karnataka steel exporter, and what discount should it offer a German buyer?",size=34,bold=True,color=WHITE)
tb(sl,0.6,3.8,12,1.3,f"Recommendation: verify emissions, and offer about 7% (about {e(N['disc_eur'])}/t) in 2027 contracts as a 50/50 cost-sharing clause, only on verified data.",size=20,color=RGBColor(0xD9,0xEE,0xF0))
tb(sl,0.6,6.2,12,0.8,["Manjunatha P · Project 1, International Business · Hot-rolled flat steel (CN 7208), India to EU · Data as of 8 December 2026"],size=13,color=RGBColor(0xB8,0xC4,0xD2))
# 2 Exec summary
sl=slide("Verified data cuts the 2027 CBAM bill from about €326 to €95 per tonne, so verify and share the cost 50/50",
 "CBAM_Calculator.xlsx (tabs 3 and 4); inputs and sources in tab 2 and README.")
card(sl,0.5,1.5,3.9,2.1,"7%",f"2027 discount offer (about {e(N['disc_eur'])}/t): half of the verified-basis cost; range 0–14%")
card(sl,4.7,1.5,3.9,2.1,"Verify: YES",f"Saves {e(N['sav'][1])}/t in 2027 and {e(N['sav'][2])}/t from 2028")
card(sl,8.9,1.5,3.9,2.1,f"{N['be']:.0f} t/yr",f"Breakeven volume ({N['be_setup']:.0f} t with a €50,000 set-up)")
tb(sl,0.5,3.95,12.3,2.8,[f"• On EU default values the 2027 CBAM cost is {e(c27d)}/t, {pct(N['pct_d'][1])} of a €665/t CFR price. Nobody can quote that; an even split would be a {pct(N['pt_rows'][1][3])} discount.",
 f"• On verified data (proxy 2.42 tCO2/t) it is {e(c27v)}/t, {pct(N['pct_v'][1])} of price, close to GTRI's 15–22% headline.",
 "• Use a clause tied to the Commission's weekly certificate price, with a per-tonne cap and a 25% price-move review trigger.",
 "• Biggest uncertainties: the verified-intensity proxy, post-2026 carbon prices (scenario €60–120), and the EU steel quota duty (50% out-of-quota)."],size=15)
# 3 Timeline
sl=slide("The money moves in 2027: certificates go on sale 1 February and are surrendered by 30 September",
 "Regulation (EU) 2023/956 as amended by (EU) 2025/2083; EPA Ireland CBAM page; Directive (EU) 2023/959; Commission price page.")
rect(sl,0.7,3.55,11.9,0.07,GREY)
ev=[("Oct 2023","Transitional reporting starts",0.7),("1 Jan 2026","Definitive phase; default mark-up 10%",2.55),("Q4 2026 price\n4 Jan 2027","Last 2026 quarterly price",4.4),("1 Feb 2027","Certificate sales open",6.0),("30 Sep 2027","Declaration and surrender for 2026 imports",7.6),("2028","Mark-up 30%; factor 0.90",9.3),("2034","CBAM factor reaches 0",11.1)]
for i,(d,t,x) in enumerate(ev):
    rect(sl,x+0.55,3.4,0.37,0.37,TEAL if i in(1,3,4) else NAVY,shape=MSO_SHAPE.OVAL)
    up=(i%2==0); yy=1.7 if up else 4.05
    tb(sl,x-0.2,yy,1.9,0.6,d,size=13,bold=True,color=NAVY,align=PP_ALIGN.CENTER); tb(sl,x-0.2,yy+0.6,1.9,1.0,t,size=11,align=PP_ALIGN.CENTER)
tb(sl,0.5,5.7,12.3,1.0,"CBAM factor (share of free allocation still granted): 2026 0.975 · 2027 0.95 · 2028 0.90 · 2029 0.775 · 2030 0.515 · 2031 0.39 · 2032 0.265 · 2033 0.14 · 2034 0",size=13,color=NAVY,bold=True)
# 4 Formula
sl=slide("The bill is embedded emissions minus a shrinking free-allocation deduction, times the certificate price",
 "Regulation (EU) 2023/956 Art. 31; Implementing Regulation (EU) 2025/2620 (Equation 6); Implementing Decision (EU) 2026/1862 (CSCF).")
boxes=[("Embedded emissions","Default 4.28 × (1 + mark-up)\nor verified value (proxy 2.42)",RED),("minus",None,None),("Free-allocation adjustment","Benchmark 1.370 × CBAM factor × CSCF (1.00)",TEAL),("equals",None,None),("Certificates per tonne","max(0, difference)",NAVY),("times",None,None),("Certificate price","€77.65 (2026 avg.)\n€85 scenario from 2027",GREY)]
x=0.4
for t,d,col in boxes:
    if d is None: tb(sl,x,2.6,0.9,0.6,t,size=14,color=GREY,align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE); x+=0.85; continue
    rect(sl,x,2.0,2.35,1.9,col); tb(sl,x+0.05,2.1,2.25,0.6,t,size=14,bold=True,color=WHITE,align=PP_ALIGN.CENTER); tb(sl,x+0.05,2.75,2.25,1.1,d.split("\n"),size=12,color=WHITE,align=PP_ALIGN.CENTER); x+=2.45
tb(sl,0.5,4.4,12.3,2.3,[f"Worked example, 2026, default case: (4.28 × 1.10 − 1.370 × 0.975 × 1.00) × €77.65 = 3.372 × €77.65 = {e(N['cost_d'][0])} per tonne.",
 f"Verified case 2026 (proxy 2.42): (2.42 − 1.336) × €77.65 = {e(N['cost_v'][0])} per tonne.",
 "The mark-up applies only to default values. The importer pays; the cost reaches the exporter through price. India's carbon market (CCTS) gives no deduction today."],size=15)
# 5 Exposure
sl=slide("Even the dirtiest reported Indian mill sits below the EU default, and the mark-up widens the gap",
 "Annex I of Implementing Reg. (EU) 2026/1740 (India, CN 7208: 4.28); BRSR / sustainability reports FY2024-25: Tata Steel, SAIL, Jindal, AM/NS India, JSW (FY26 BRSR 2.423); AM/NS national average (14% gap); Min. of Steel 2.54.")
cd=CategoryChartData(); cd.categories=["EU default 4.28","Default + 30% (2028+)","Tata Steel standalone","SAIL","Jindal Steel","India average (approx.)","JSW Steel FY26","AM/NS India"]; cd.add_series("tCO2 per tonne",[4.28,5.564,3.20,3.01,2.79,2.54,2.423,2.18])
gf=sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(0.5),Inches(1.4),Inches(8.6),Inches(5.3),cd); ch=gf.chart; style_chart(ch,False,10)
pl=ch.plots[0]; pl.has_data_labels=True; pl.data_labels.number_format='0.00'; pl.data_labels.number_format_is_linked=False; pl.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END; pl.gap_width=50
for i,col in enumerate([RED,RED,GREY,GREY,GREY,GREY,TEAL,TEAL]):
    pt=pl.series[0].points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb=col
ch.value_axis.has_major_gridlines=False; ch.value_axis.maximum_scale=6.5; ch.value_axis.minimum_scale=0
tb(sl,9.3,1.7,3.6,4.8,["Reading the chart","Red: what the EU assumes without verified data (read from the official annex).","Grey and teal: company-wide Scope 1+2 per tonne of crude steel, FY2024-25 (JSW FY26).","These are proxies. CBAM counts direct emissions of the product, so a verifier will produce a different number.","Model range: 2.18 (low), 2.42 (base, JSW, a Karnataka producer), 3.20 (high)."],size=12)
# 6 Imports
sl=slide("India's EU hot-rolled volumes halved after 2024; Italy, Belgium, Spain and Denmark take almost all, Germany almost none",
 "EU Trade Explorer / Eurostat Comext extract (CN 7208, imports from India, 2023–Sep 2026); TradeStat (India exports); Eurometal Nov–Dec 2026 for current prices.")
cd=CategoryChartData(); cd.categories=["2024","2025","Jan–Sep 2026"]; cd.add_series("Mt",[1.584,0.806,0.713])
gf=sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(0.5),Inches(1.4),Inches(5.6),Inches(5.2),cd); ch=gf.chart; style_chart(ch,False)
pl=ch.plots[0]; pl.has_data_labels=True; pl.data_labels.number_format='0.00" Mt"'; pl.data_labels.number_format_is_linked=False; pl.gap_width=80
pl.series[0].format.fill.solid(); pl.series[0].format.fill.fore_color.rgb=NAVY; ch.value_axis.has_major_gridlines=False
ch.has_title=True; ch.chart_title.text_frame.text="EU imports of CN 7208 from India"; ch.chart_title.text_frame.paragraphs[0].font.size=Pt(13)
card(sl,6.5,1.5,3.0,1.9,"€579/t","2025 official average import value (806,000 t, €467m)")
card(sl,9.8,1.5,3.0,1.9,"€665/t","Model unit value: Indian HRC booked late Nov 2026 at $720–725 CFR")
tb(sl,6.5,3.75,6.3,3.0,["• 2025 destinations (EU Trade Explorer): Italy 282 kt (35%), Belgium 256 kt (32%), Spain 132 kt (16%), Denmark 126 kt (16%). Germany: about 40 t.","• Official unit values: 2024 €657/t; 2025 €579/t; Jan–Sep 2026 €544/t (Italy €501, Belgium €583, Spain €596); Aug 2026 €685; Sep €632.","• Customs values lag contracts by months, so €665 (current spot) is the base; €544 is the low case.","• India's own HS 7208 exports were $1.24bn in 2025 (TradeStat); the EU took about 42% of that value."],size=12)
# 7 Cost line chart
sl=slide(f"Per tonne, default values cost {e(N['cost_d'][0])} in 2026 and {e(N['cost_d'][8])} by 2034; verified data costs {e(N['cost_v'][0])} to {e(N['cost_v'][8])}",
 "CBAM_Calculator.xlsx tab 3. 2026 price €77.65 = average of Q1–Q3 official prices; 2027+ €85 scenario. Verified = proxy 2.42 tCO2/t.")
cd=CategoryChartData(); cd.categories=[str(y) for y in Y]; cd.add_series("Default values",[round(v,1) for v in N["cost_d"]]); cd.add_series("Verified data (proxy)",[round(v,1) for v in N["cost_v"]])
gf=sl.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,Inches(0.5),Inches(1.4),Inches(8.6),Inches(5.3),cd); ch=gf.chart; style_chart(ch)
ch.plots[0].has_data_labels=True; dl=ch.plots[0].data_labels; dl.number_format='€#,##0'; dl.number_format_is_linked=False; dl.position=XL_LABEL_POSITION.ABOVE; dl.font.size=Pt(9)
for s,col in zip(ch.plots[0].series,[RED,TEAL]): s.format.line.color.rgb=col; s.format.line.width=Pt(2.5); s.marker.format.fill.solid(); s.marker.format.fill.fore_color.rgb=col; s.smooth=False
ch.value_axis.has_major_gridlines=True; ch.value_axis.major_gridlines.format.line.color.rgb=RGBColor(0xDD,0xDD,0xDD); ch.value_axis.tick_labels.number_format='€#,##0'; ch.value_axis.tick_labels.number_format_is_linked=False
tb(sl,9.4,1.7,3.5,4.8,["Why costs rise","The free-allocation deduction falls from 1.34 to 0 tCO2/t as the CBAM factor falls.","The default mark-up rises to 30% in 2028 and stays.",f"Verification saves {e(N['sav'][1])}/t in 2027 and {e(N['sav'][2])}/t from 2028.","The 2026 price is not a forecast of later years."],size=13)
# 8 % of unit value
sl=slide(f"On default values CBAM eats {pct(N['pct_d'][1])} of the price in 2027; on verified data it is {pct(N['pct_v'][1])}, matching the GTRI headline",
 "CBAM_Calculator.xlsx tab 3 (unit value €665/t held constant); GTRI via Business Standard, 31 Dec 2025 (15–22%).")
cd=CategoryChartData(); cd.categories=[str(y) for y in Y]; cd.add_series("Default values",[round(v*100,1) for v in N["pct_d"]]); cd.add_series("Verified data (proxy)",[round(v*100,1) for v in N["pct_v"]])
gf=sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(0.5),Inches(1.4),Inches(8.6),Inches(5.3),cd); ch=gf.chart; style_chart(ch)
ch.plots[0].has_data_labels=True; dl=ch.plots[0].data_labels; dl.number_format='0"%"'; dl.number_format_is_linked=False; dl.font.size=Pt(9); dl.position=XL_LABEL_POSITION.OUTSIDE_END
for s,col in zip(ch.plots[0].series,[RED,TEAL]): s.format.fill.solid(); s.format.fill.fore_color.rgb=col
ch.value_axis.has_major_gridlines=False; ch.value_axis.maximum_scale=80
tb(sl,9.4,1.7,3.5,4.8,["GTRI's 15–22% sits on the teal bars (2028–2030).","An exporter on default values faces 39–71%.","If the unit value were the official 2025 level (€579/t) every percentage would be about 15% higher.","Takeaway: the headline understates the risk for exporters who cannot verify."],size=13)
# 9 Pass-through
sl=slide(f"A 50/50 split on verified data means a 7% discount; the same split on default values would mean {pct(N['pt_rows'][1][3])}",
 "CBAM_Calculator.xlsx tab 4, section A. Unit value €665/t; 2027 certificate price €85 (scenario).")
pt=N["pt_rows"]; data=[["Exporter absorbs","Default: €/t","Default: discount","Verified: €/t","Verified: discount","Net price, verified"]]+[[f"{r[1]*100:.0f}%",f"{r[2]:,.0f}",pct(r[3],1),f"{r[4]:,.0f}",pct(r[5],1),f"€{r[6]:,.0f}"] for r in pt]
table(sl,0.5,1.7,12.3,2.4,data,[2.3,2.0,2.1,2.0,2.1,1.8],size=14)
tb(sl,0.5,4.4,12.3,2.4,[f"• Recommended: 7.1% (about {e(N['disc_eur'])}/t), conditional on verified data, written as a cost-sharing clause.",
 f"• Walk-away: 14.3% ({e(c27v)}/t), the most worth conceding when the buyer insists the exporter bears everything.",
 f"• Market cross-check: Indian HRC delivered duty paid in Spain is about {e(N['ddp_spread'])}/t above CFR, closer to the verified-basis cost than to the {e(c27d)} default-basis cost."],size=15)
# 10 Verification
sl=slide(f"Verification pays back above about {N['be']:.0f} tonnes a year; at 100,000 t it is worth about €{N['npv']/1e6:,.0f} million",
 "CBAM_Calculator.xlsx tab 4 section C and tab 5 Grid 4. Verification cost €5,000–50,000 per installation (market estimate; CBAMGuide).")
card(sl,0.5,1.5,3.0,1.8,f"{N['be']:.0f} t/yr","Breakeven: annual cost €25,000 ÷ saving €231/t")
card(sl,3.7,1.5,3.0,1.8,f"€{N['npv']/1e6:,.0f}m","NPV 2027–34 at 100,000 t/yr, 10% discount rate")
card(sl,6.9,1.5,3.0,1.8,f"€{N['exp_share']/1e6:,.0f}m","Exporter's share at a 50% split (buyer keeps the rest)")
card(sl,10.1,1.5,2.7,1.8,"< 650 t","Worst-case breakeven in grid: €60 price, €100,000/yr")
cd=CategoryChartData(); xs=[0,100,200,300,400,500,600]; cd.categories=[str(x) for x in xs]; cd.add_series("Net benefit, € thousand (2027)",[round((N['sav'][1]*x-25000)/1000,1) for x in xs])
gf=sl.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,Inches(0.5),Inches(3.5),Inches(7.2),Inches(3.3),cd); ch=gf.chart; style_chart(ch,False,10)
s=ch.plots[0].series[0]; s.format.line.color.rgb=NAVY; s.smooth=False; ch.has_title=True; ch.chart_title.text_frame.text="Net benefit of verifying vs tonnes shipped (€ thousand)"; ch.chart_title.text_frame.paragraphs[0].font.size=Pt(11)
ch.value_axis.has_major_gridlines=False
tb(sl,8.0,3.6,4.9,3.2,["• The saving accrues first to the EU importer; the exporter keeps only the share it negotiates, plus the order.","• Set-up cost €50,000 (assumption) lifts breakeven only to 132 t/yr.","• Verification must be by a verifier accredited under Delegated Reg. (EU) 2025/2551; capacity in India is tight."],size=13)
# 11 Risks
sl=slide("Four risks can change the answer: carbon price, rule changes, quota duty and the US alternative",
 "Reg. (EU) 2026/1384; Implementing Reg. (EU) 2026/1740; Decision (EU) 2026/1862; ABN AMRO, Argus; Outlook Business/GTRI on US Section 232.")
data=[["Risk","What we know (Dec 2026)","Effect on the recommendation"],
["EU carbon price","Q1–Q3 2026: €75.36, €75.28, €82.32. Dec-27 future about €86. Analysts see €97–149 by 2030.","At €120 the 2027 verified cost is €134/t (20% of price); at €60 it is €67/t. Verify in every case."],
["Rule changes","Default values corrected retroactively (2026/1740, 31 Jul 2026). CSCF set only to 2030. Q4 price due 4 Jan 2027.","Re-run the workbook after each change; clause includes a change-in-law adjustment."],
["EU steel quota duty","Reg. 2026/1384 from 1 Jul 2026: 50% duty out-of-quota (about €330/t here). India quota about 1.64 Mt in total (secondary source).","Can outweigh CBAM; secure quota first, then price CBAM. Not modelled."],
["US alternative","US Section 232: 50% on Indian steel; proposed new Section 301 duties exclude Section 232 goods.","EU in-quota steel pays CBAM only; the US charges 50% on every tonne."]]
table(sl,0.5,1.5,12.3,4.6,data,[2.2,5.3,4.8],size=12)
# 12 Recommendation
sl=slide("Recommendation: verify now, offer about 7% on verified data, and sign a price-linked cost-sharing clause",
 "CBAM_Calculator.xlsx; README.md source log; Source_Log.csv. Clause is a drafting aid, not legal advice.")
tb(sl,0.5,1.4,6.2,5.3,["Contract clause (summary)","1. Seller supplies installation-level verified emissions (accredited verifier, Reg. (EU) 2025/2546) before first shipment.","2. CBAM Cost per shipment = certificates surrendered (net of free-allocation adjustment) × Commission certificate price.","3. Seller bears 50%, capped at €[__]/t; Buyer bears the rest.","4. Review if the weekly price moves more than 25% from €85 for four weeks.","5. Change-in-law adjustment keeps the same split."],size=13)
tb(sl,7.0,1.4,5.8,5.3,["Key sources","European Commission: Price of CBAM certificates (taxation-customs.ec.europa.eu)","EUR-Lex (read directly): Implementing Regs. (EU) 2025/2620; 2026/1740 (India default 4.28); Decision 2026/1862 (CSCF 100%); 2025/2547 (methods)","Company BRSR / sustainability reports: JSW, Tata Steel, SAIL, Jindal, AM/NS India","Eurometal (Nov–Dec 2026 prices); EU Trade Explorer (official import volumes and values)","GTRI via Business Standard (31 Dec 2025)","Open items: Q4 2026 price (4 Jan 2027); real verified intensity; verifier quotes and accreditation list."],size=12)
prs.save("/mnt/user-data/outputs/CBAM_Deck.pptx"); print("deck saved")
