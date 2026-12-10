import json
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
V=json.load(open('/home/claude/vals.json')); RB=json.load(open('/home/claude/robust.json')); NRB=len(RB); NHEAD0=sum(1 for r in RB if r['headline']==0); K=V['kpi']; ts={r['raw']:r for r in V['ts']}
G=RGBColor(0x1F,0x29,0x33); BL=RGBColor(0x1F,0x6F,0xEB); GN=RGBColor(0x2E,0x9E,0x5B); GY=RGBColor(0x9A,0xA5,0xB1); WH=RGBColor(255,255,255); RDc=RGBColor(0xD6,0x45,0x45); LT=RGBColor(0xF0,0xF4,0xF8)
prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
blank=prs.slide_layouts[6]
pct=lambda x,d=1: f"{x*100:.{d}f}%"
g=V['grid']; L={x['o']:x for x in V['landed']}; SC={x['o']:x for x in V['score']}
rec=V['dec_rec']; alt=V['dec_alts']
def tx(sl,x,y,w,h,text,size=18,bold=False,color=G,align=PP_ALIGN.LEFT,anchor=MSO_ANCHOR.TOP):
    tb=sl.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=tb.text_frame; tf.word_wrap=True; tf.vertical_anchor=anchor
    tf.margin_left=tf.margin_right=Inches(0.05)
    lines=text if isinstance(text,list) else [text]
    for i,t in enumerate(lines):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.alignment=align
        r=p.add_run(); r.text=t; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=color; r.font.name='Calibri'
        p.space_after=Pt(6)
    return tb
def slide(title,n,src=None):
    sl=prs.slides.add_slide(blank)
    bar=sl.shapes.add_shape(1,0,0,prs.slide_width,Inches(0.12)); bar.fill.solid(); bar.fill.fore_color.rgb=BL; bar.line.fill.background()
    tx(sl,0.6,0.35,12.1,1.0,title,28,True)
    tx(sl,12.2,7.05,0.8,0.3,str(n),11,color=GY,align=PP_ALIGN.RIGHT)
    if src: tx(sl,0.6,7.0,11.4,0.35,src,10.5,color=RGBColor(0x52,0x60,0x6D))
    return sl
def table(sl,x,y,w,rows,colw,size=13,rowh=0.42):
    t=sl.shapes.add_table(len(rows),len(rows[0]),Inches(x),Inches(y),Inches(w),Inches(rowh*len(rows))).table
    for j,cw in enumerate(colw): t.columns[j].width=Inches(cw)
    for i,r in enumerate(rows):
        for j,v in enumerate(r):
            c=t.cell(i,j); c.text=str(v); p=c.text_frame.paragraphs[0]; p.font.size=Pt(size); p.font.name='Calibri'
            c.margin_left=c.margin_right=Inches(0.08); c.vertical_anchor=MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if i==0: c.fill.fore_color.rgb=G; p.font.color.rgb=WH; p.font.bold=True
            else: c.fill.fore_color.rgb=WH if i%2 else LT; p.font.color.rgb=G
    return t
def style_chart(ch,legend=True,size=12):
    ch.font.size=Pt(size); ch.font.name='Calibri'
    ch.has_legend=legend
    if legend: ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False

SRC1='Source: TradeStat (Ministry of Commerce), HS 85076000, report of 8 Dec 2026.'
# 1 title
sl=prs.slides.add_slide(blank); bg=sl.shapes.add_shape(1,0,0,prs.slide_width,prs.slide_height); bg.fill.solid(); bg.fill.fore_color.rgb=G; bg.line.fill.background()
tx(sl,0.8,2.0,11.5,1.6,'China or China+1?',54,True,WH)
tx(sl,0.8,3.4,11.5,1.2,'A landed-cost and supplier-diversification model for lithium-ion cell imports into Bengaluru',26,False,RGBColor(0xBC,0xCC,0xDC))
tx(sl,0.8,5.6,11.5,0.8,'Portfolio project #4 (Import)  |  Data checked 9 December 2026',16,False,GY)
# 2 decision
sl=slide("Do not shift volume away from China on cost grounds; pre-qualify a second source",2,'Source: LiIon_Import_Model.xlsx (6_Decision). Price premia, disruption odds and loss per kWh are assumptions with ranges.')
cards=[(f"{rec*100:.0f}%",'shift from China by FY2028 on cost grounds'),(f"-US${-g['A|Base']['net'][1]:.2f}",'net benefit per kWh at a 20% shift (Base)'),(f"US${V['dec_revM']:,.0f}",'loss per undelivered kWh needed for a shift to pay (assumed US$40)')]
for i,(a_,b_) in enumerate(cards):
    x=0.6+i*4.15; r=sl.shapes.add_shape(1,Inches(x),Inches(1.7),Inches(3.9),Inches(2.3)); r.fill.solid(); r.fill.fore_color.rgb=LT; r.line.fill.background()
    tx(sl,x+0.15,1.85,3.6,1.0,a_,44,True,BL); tx(sl,x+0.15,2.95,3.6,1.0,b_,16)
tx(sl,0.6,4.3,12.1,2.5,[f"Alternatives to pre-qualify: {alt} (top origin scores); Vietnam and Malaysia are cheapest.",
 f"The alternatives land {pct(V['dec_altprem'],0)} above China on the shifted volume; a shift would pay only below about {pct(V['dec_sunkprem'],0)}.",
 f"The headline is 0% in {NHEAD0} of {NRB} price-case runs; only with Low premia does a certain China outage make a shift pay."],18)
# 3 imports
sl=slide(f"India imported US${V['ts_total'][3]/1000:.1f} bn in FY2025-26 (+{pct(K['growth']['fy26'],0)}); China supplied {pct(K['china']['fy26'],0)}",3,SRC1+' Country of origin as recorded by TradeStat.')
cd=CategoryChartData(); fys=['FY2022-23','FY2023-24','FY2024-25','FY2025-26']; cd.categories=fys
cd.add_series('China',[round(ts['CHINA P RP']['v'][i]/1000,2) for i in range(4)]); cd.add_series('Hong Kong',[round(ts['HONG KONG']['v'][i]/1000,2) for i in range(4)])
cd.add_series('All other countries',[round((V['ts_total'][i]-ts['CHINA P RP']['v'][i]-ts['HONG KONG']['v'][i])/1000,2) for i in range(4)])
gf=sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED,Inches(0.6),Inches(1.5),Inches(8),Inches(5.3),cd); ch=gf.chart; style_chart(ch)
for s_,c in zip(ch.series,[BL,RGBColor(0x7F,0xB0,0xF5),GY]): s_.format.fill.solid(); s_.format.fill.fore_color.rgb=c
ch.value_axis.has_major_gridlines=False; ch.value_axis.has_title=True; ch.value_axis.axis_title.text_frame.text='US$ billion'; ch.value_axis.axis_title.text_frame.paragraphs[0].font.size=Pt(12)
tx(sl,9.0,1.7,3.9,5,[f"Apr-Sep 2026: US${V['ts_total'][5]/1000:.2f} bn, +{pct(K['growth']['ytd26'],0)} on Apr-Sep 2025 (flag F, provisional).",f"China share: {pct(K['china']['fy25'],0)} in FY2024-25, {pct(K['china']['fy26'])} in FY2025-26, {pct(K['china']['ytd26'])} in Apr-Sep 2026.",f"HHI {K['hhi']['fy26']:,.0f} (above 2,500 = highly concentrated).",f"Quantity {V['qty_mnos']:,.0f} million NOS, +{pct(V['qty_growth'],0)}."],16)
# 4 shares
top8=sorted(V['ts'],key=lambda r:-r['v'][3])[:8]
sl=slide(f"Hong Kong adds {pct(ts['HONG KONG']['sh'][3])}; every other country is under {pct(ts['KOREA RP']['sh'][3]+0.0005,0)} each",4,SRC1)
cd=CategoryChartData(); cd.categories=[r['name'] for r in top8][::-1]; cd.add_series('Share of FY2025-26 value (%)',[round(r['sh'][3]*100,1) for r in top8][::-1])
gf=sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.6),Inches(1.5),Inches(8.2),Inches(5.3),cd); ch=gf.chart; style_chart(ch,False)
ch.plots[0].has_data_labels=True; ch.plots[0].data_labels.number_format='0.0"%"'; ch.plots[0].data_labels.number_format_is_linked=False; ch.plots[0].data_labels.font.size=Pt(12)
ch.series[0].format.fill.solid(); ch.series[0].format.fill.fore_color.rgb=GY; ch.value_axis.has_major_gridlines=False; ch.value_axis.maximum_scale=100; ch.value_axis.minimum_scale=0
pt=ch.series[0].points[len(top8)-1]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb=BL
tx(sl,9.1,1.7,3.8,5,[f"Non-China imports: US${V['kpi']['nonchina']['fy26']:,.0f} m in FY2025-26.",f"With Hong Kong, China-linked share is {pct(K['chinahk']['fy26'])}.","Hong Kong is a trading hub, so it is not modelled as an alternative origin.",f"South Korea is the largest other source: US${ts['KOREA RP']['v'][3]:,.0f} m."],16)
# 5 duty
sl=slide("A pack-maker pays 5% on cells, not 20%; Japan and Korea 0%, ASEAN 6%",5,'Source: Notif. 45/2025-Customs, 02/2026-Customs, 46/2011-Customs (ASEAN), 69/2011 (Japan) and 152/2009 (Korea) compiled tables; ICEGATE. IGST 18% is creditable.')
d=V['dutylines']
table(sl,0.6,1.6,12.1,[['Duty line (HS 8507 60 00)','BCD','Basis'],['Tariff rate (ICEGATE)',pct(d['mfn'],0),'ICEGATE; Circular 45/2026-Customs'],['S.No.319/321 cells for battery or pack making',pct(d['cell'],0),'End-use condition; valid to 31 Mar 2028'],['S.No.322 EV battery pack',pct(d['pack'],0),'Notif. 45/2025-Customs'],['Japan CEPA, 8506-8508 all goods','0.0%','Entry 650 (compiled table); proof of origin'],['Korea CEPA, 850730-850790','0.0%','Entry 808 (compiled table); proof of origin'],['ASEAN-India, 850740-850819','6.0%','Entry 1311; above the 5% concession'],['EU FTA','Not found','Not assumed']],[5.6,1.6,4.9],14,0.45)
tx(sl,0.6,5.5,12.1,1.4,["The PRD's 20% is the tariff rate, not the rate this buyer pays.","The lower of the FTA rate and the concession applies: Japan and Korea 0%; ASEAN 5%. India-EU FTA signing expected 16 Dec 2026; no cell schedule found."],16)
# 6 landed
sl=slide(f"Alternatives land {min(x['idxA'] for x in V['landed'] if x['o']!='China')-100:.0f}% to {max(x['idxA'] for x in V['landed'])-100:.0f}% above China, even with Japan and Korea at 0% duty",6,'Source: LiIon_Import_Model.xlsx (5_Scoring). Premia vs China are assumptions anchored to BNEF 2025 (cell US$74/kWh; China pack US$84; Europe pack +56%).')
cd=CategoryChartData(); cd.categories=[x['o'].replace(' (Poland/Hungary)','') for x in V['landed']]
cd.add_series('Today: 5% BCD; verified FTA rates',[round(x['idxA'],1) for x in V['landed']]); cd.add_series('If concession lapses: 10% BCD',[round(x['idxC'],1) for x in V['landed']])
gf=sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(0.6),Inches(1.5),Inches(8.6),Inches(5.3),cd); ch=gf.chart; style_chart(ch)
ch.plots[0].has_data_labels=True; ch.plots[0].data_labels.number_format='0'; ch.plots[0].data_labels.number_format_is_linked=False; ch.plots[0].data_labels.font.size=Pt(11)
ch.series[0].format.fill.solid(); ch.series[0].format.fill.fore_color.rgb=BL; ch.series[1].format.fill.solid(); ch.series[1].format.fill.fore_color.rgb=GN
ch.value_axis.has_major_gridlines=False; ch.value_axis.minimum_scale=0
tx(sl,9.5,1.7,3.5,5,[f"China landed cost: US${V['dec_chinaland']:.1f}/kWh (Rs {V['dec_chinars']:,.0f}).","Index = landed cost vs China = 100.","EU is on the 'EU-27 total' scale proxy."],16)
# 7 ranking
S=sorted(V['score'],key=lambda s:-s['score']); SC={x['o']:x for x in V['score']}
sl=slide(f"{S[0]['o']} scores highest; China ranks {SC['China']['rank']} at {SC['China']['score']:.1f}",7,'Source: LiIon_Import_Model.xlsx (5_Scoring). Weights: landed cost 35%, safety 25%, duty 20%, scale 20%. Scale = FY2025-26 value shipped to India (TradeStat).')
cd=CategoryChartData(); cd.categories=[s['o'].replace(' (Poland/Hungary)','') for s in S][::-1]; cd.add_series('Origin score',[round(s['score'],1) for s in S][::-1])
gf=sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.6),Inches(1.5),Inches(8.2),Inches(5.3),cd); ch=gf.chart; style_chart(ch,False)
ch.plots[0].has_data_labels=True; ch.plots[0].data_labels.number_format='0.0'; ch.plots[0].data_labels.number_format_is_linked=False; ch.plots[0].data_labels.font.size=Pt(12)
ch.series[0].format.fill.solid(); ch.series[0].format.fill.fore_color.rgb=GN; ch.value_axis.has_major_gridlines=False; ch.value_axis.maximum_scale=100; ch.value_axis.minimum_scale=0
for i,s in enumerate(S[::-1]):
    if s['o']=='China': p=ch.series[0].points[i]; p.format.fill.solid(); p.format.fill.fore_color.rgb=BL
tx(sl,9.1,1.7,3.8,5,["Risk ratings, disruption odds and weights are assumptions (workbook tab 5_Scoring).","China scores well on cost and scale, badly on safety.","South Korea leads on scale and duty (0% BCD)."],16)
# 8 net benefit
sl=slide("The expected saving never covers the extra cost, even if China stops supply for 60 days",8,'Source: LiIon_Import_Model.xlsx (6_Decision). Net = expected disruption saving - extra landed cost - qualification cost, US$ per kWh of total volume.')
cd=CategoryChartData(); cd.categories=['0%','20%','30%','40%']
for key,lab in [('A|Low','A, low odds'),('A|Base','A, base odds'),('A|High','A, high odds'),('B|Base','B, China shock'),('C|Base','C, concession lapses')]: cd.add_series(lab,[round(v,2) for v in g[key]['net']])
gf=sl.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,Inches(0.6),Inches(1.5),Inches(8.2),Inches(5.3),cd); ch=gf.chart; style_chart(ch)
for s_,c in zip(ch.series,[GY,BL,GN,RDc,RGBColor(0xB8,0x86,0x0B)]): s_.format.line.color.rgb=c; s_.format.line.width=Pt(2.5); s_.smooth=False
ch.value_axis.has_major_gridlines=False; ch.category_axis.tick_label_position=XL_TICK_LABEL_POSITION.LOW; ch.value_axis.has_title=True; ch.value_axis.axis_title.text_frame.text='US$ per kWh'; ch.value_axis.axis_title.text_frame.paragraphs[0].font.size=Pt(12)
tx(sl,9.1,1.7,3.8,5,[f"Shift to {alt}.",f"Base, 20% shift: net -US${-g['A|Base']['net'][1]:.2f}/kWh.",f"Average premium on shifted volume {pct(V['dec_altprem'],0)}; a shift pays below about {pct(V['dec_sunkprem'],0)}."],16)
# 9 scenarios
assert all(v["rec"]==g["A|Base"]["rec"] for v in g.values())
sl=slide("At Base premia the answer is 0% in all nine scenario and probability cases",9,'Source: LiIon_Import_Model.xlsx (6_Decision). Cells show the largest shift with net >= 0 and net US$/kWh at 20%. In B, China probability is 100%.')
rows=[['Scenario','P(China) Low','Base','High']]
for s_,lab in [('A','A  Today: 5% BCD'),('B','B  China shock'),('C','C  Concession lapses')]: rows.append([lab]+[f"{g[f'{s_}|{c}']['rec']*100:.0f}%  (net {g[f'{s_}|{c}']['net'][1]:.2f})" for c in ['Low','Base','High']])
table(sl,0.6,1.7,12.1,rows,[3.4,2.9,2.9,2.9],16,0.65)
tx(sl,0.6,4.7,12.1,2,["Low / Base / High China-disruption odds: 5% / 15% / 30% a year (assumptions).","Scenario C lifts BCD to 10% on every origin except Japan and Korea (0%) and ASEAN (6%); it narrows the gap but does not close it."],17)
# 10 what would change
sl=slide("What would change the call: much cheaper alternatives or a much costlier outage",10,'Source: LiIon_Import_Model.xlsx (6_Decision). Reversal test = Scenario C with verified FTA rates; break-even odds above 100% are unreachable.')
items=[('1',f"Alternatives within about {pct(V['dec_sunkprem'],0)} of China's landed cost on shifted volume (today {pct(V['dec_altprem'],0)})"),('2',f"A lost kWh of output costing about US${V['dec_revM']:,.0f} (assumed US$40)"),('3',f"Low premia plus a certain China outage (Scenario B) makes a shift pay, but at Base odds it does not; the 5% concession lapsing alone is not enough (40% still nets {V['rev_net40']:.2f} US$/kWh)")]
for i,(a_,b_) in enumerate(items):
    y=1.7+i*1.3; o=sl.shapes.add_shape(9,Inches(0.7),Inches(y),Inches(0.9),Inches(0.9)); o.fill.solid(); o.fill.fore_color.rgb=BL; o.line.fill.background()
    tx(sl,0.7,y+0.12,0.9,0.7,a_,28,True,WH,PP_ALIGN.CENTER); tx(sl,1.9,y+0.1,10.8,1.0,b_,20)
tx(sl,0.6,5.8,12.1,1.1,f"Re-run in {NRB} price-case settings (Low, Base, High, Observed; FTA on and off): headline 0% in {NHEAD0}. Workbook tab 7_Robustness.",18)
# 11 limits
sl=slide("What I could not verify, and what that does to the answer",11,'Full source log: workbook tab 1_Sources and Source_Log.csv.')
tx(sl,0.6,1.6,12.1,5.3,["TradeStat's F flag (Apr-Sep 2026) is not defined in the exports; those months are provisional. Oct-Dec 2026 are not yet available.","Comtrade: no 2024-25 data for Vietnam; no quantity for Korea, Indonesia, Vietnam. Unit values mix cells and packs, so prices by origin stay assumptions.","ASEAN entry 1311 is the 2011 text; the Japan and Korea rates come from compiled tables (to 2021), not the Gazette.","EU FTA rate for 8507 60: not found, not assumed.","DGTR portal not queried; a web search found no Indian anti-dumping case on Li-ion cells.","Origin premia, disruption odds, loss per kWh, qualification cost and volume are assumptions with ranges."],18)
# 12 next steps
sl=slide("Next steps and sources",12,'Data checked 9 December 2026. Not investment or legal advice.')
tx(sl,0.6,1.5,6.0,5.3,["Next steps","1. Pre-qualify one non-China origin (BIS CRS, samples, audit).","2. Confirm the Japan and Korea rates in the Gazette; find the EU-FTA rate.","3. Check amendments to ASEAN entry 1311.","4. Watch S.No.319/321 renewal before 31 Mar 2028."],17)
tx(sl,6.9,1.5,6.0,5.3,["Sources","TradeStat HS 85076000 (8 Dec 2026); ICEGATE; UN Comtrade","Notif. 45/2025, 02/2026, 46/2011, 69/2011, 152/2009-Customs; Circular 45/2026","CBIC Instruction 19/2023 (Japan CEPA)","Business Today, 22 Oct 2026; Koan Advisory 2026","BloombergNEF, 9 Dec 2025; BIS Scheme II","Business Standard, 22 Nov 2026; EC COM(2026) 483"],15)
prs.save('/mnt/user-data/outputs/LiIon_Deck.pptx'); print('deck ok',len(prs.slides))
