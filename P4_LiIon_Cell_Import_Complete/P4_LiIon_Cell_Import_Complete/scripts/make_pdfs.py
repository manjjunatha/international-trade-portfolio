import json
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak
V=json.load(open('/home/claude/vals.json')); RB=json.load(open('/home/claude/robust.json')); NRB=len(RB); NHEAD0=sum(1 for r in RB if r['headline']==0); LOWB=[r for r in RB if any(v>0 for v in r['recs'].values())]
G=colors.HexColor('#1F2933'); BL=colors.HexColor('#1F6FEB'); LG=colors.HexColor('#E4E7EB')
def st(n,sz,**k): return ParagraphStyle(n,fontName=k.pop('f','Helvetica'),fontSize=sz,leading=sz*1.3,textColor=k.pop('c',G),**k)
H1=st('h1',15,f='Helvetica-Bold',spaceAfter=3); H2=st('h2',10.5,f='Helvetica-Bold',spaceBefore=6,spaceAfter=2,c=BL)
P=st('p',8.6,spaceAfter=2); PS=st('ps',7.2,c=colors.HexColor('#52606D')); BUL=st('b',8.6,leftIndent=9,bulletIndent=0,spaceAfter=1)
pct=lambda x,d=1: f"{x*100:.{d}f}%"
K=V['kpi']; g=V['grid']; L={x['o']:x for x in V['landed']}; SC={x['o']:x for x in V['score']}
rec=V['dec_rec']; alt=V['dec_alts']; ts={r['raw']:r for r in V['ts']}
cn=ts['CHINA P RP']; hk=ts['HONG KONG']
non=[x for x in V['landed'] if x['o']!='China']; lo=min(x['idxA'] for x in non)-100; hi=max(x['idxA'] for x in non)-100
netA=-g['A|Base']['net'][1]
def tbl(data,cw,hdr=True,fs=7.8):
    t=Table(data,colWidths=cw,repeatRows=1)
    sty=[('FONT',(0,0),(-1,-1),'Helvetica',fs),('GRID',(0,0),(-1,-1),0.3,colors.HexColor('#BCCCDC')),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('TOPPADDING',(0,0),(-1,-1),2),('BOTTOMPADDING',(0,0),(-1,-1),2)]
    if hdr: sty+=[('BACKGROUND',(0,0),(-1,0),G),('TEXTCOLOR',(0,0),(-1,0),colors.white),('FONT',(0,0),(-1,0),'Helvetica-Bold',fs)]
    t.setStyle(TableStyle(sty)); return t
def box(text):
    t=Table([[Paragraph(text,st('bx',9.2,c=colors.white))]],colWidths=[174*mm]); t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),G),('LEFTPADDING',(0,0),(-1,0),7),('RIGHTPADDING',(0,0),(-1,-1),7),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)])); return t
def footer(c,d):
    c.saveState(); c.setFont('Helvetica',7); c.setFillColor(colors.HexColor('#52606D'))
    c.drawString(18*mm,10*mm,'China or China+1? Li-ion cell imports into Bengaluru | Data checked 9 Dec 2026 | Not investment or legal advice'); c.drawRightString(192*mm,10*mm,f'Page {d.page}'); c.restoreState()
headline=(f"<b>Recommendation: {rec*100:.0f}% shift from China on cost grounds.</b> Alternatives to pre-qualify: <b>{alt}</b> (top origin scores); Vietnam and Malaysia are the cheapest. "
 f"At Base inputs a 20% shift nets -US${netA:.2f}/kWh. The alternatives land {pct(V['dec_altprem'],0)} above China on the shifted volume; a shift pays only below about {pct(V['dec_sunkprem'],0)}, even with qualification already paid for. "
 f"<b>Robust:</b> the headline is 0% in {NHEAD0} of {NRB} price-case runs (Low, Base, High, Observed; FTA rates on and off). Only with Low premia does a certain China outage (Scenario B) make a shift pay, and at Base odds it still does not. At Base premia a shift needs a loss of about US${V['dec_revM']:,.0f} per undelivered kWh (assumed US$40).")
dut=V['dutylines']
duty_rows=[['Duty line (HS 8507 60 00)','BCD','Basis'],
 ['Tariff rate (ICEGATE)',pct(dut['mfn'],0),'ICEGATE; Circular 45/2026-Customs'],
 ['S.No.325 all other 8507 60 00',pct(dut['c325'],0),'Notif. 45/2025-Customs'],
 ['S.No.319/321 cells for battery or pack making',pct(dut['cell'],0),'End-use condition 3; to 31 Mar 2028 (Notif. 02/2026)'],
 ['S.No.322 EV battery pack',pct(dut['pack'],0),'Notif. 45/2025-Customs'],
 ['Japan CEPA, 8506-8508 all goods','0.0%','Entry 650, compiled table; proof of origin'],
 ['Korea CEPA, 850730-850790','0.0%','Notif. 152/2009 entry 808, compiled table'],
 ['ASEAN-India, 850740-850819 (Appendix I)','6.0%','Notif. 46/2011 entry 1311; above the 5% concession'],
 ['EU FTA','Not found','Not assumed']]
orig_rows=[['Origin','FY2025-26 US$ m','Share','Landed idx (A)','Landed idx (C)','Score','Rank']]
for o in V['orig']:
    v=SC[o]['imp']; orig_rows.append([o if o!='EU (Poland/Hungary)' else 'EU-27 (TradeStat total)',f"{v:,.1f}",pct(v/V['ts_total'][3],1),f"{L[o]['idxA']:.0f}",f"{L[o]['idxC']:.0f}",f"{SC[o]['score']:.1f}",str(SC[o]['rank'])])
scen=[['Scenario','P(China) Low','Base','High']]
for s,lab in [('A','A Today: 5% BCD'),('B','B China shock (P=100%)'),('C','C Concession lapses (10% BCD)')]:
    scen.append([lab]+[f"{g[f'{s}|{c}']['rec']*100:.0f}% (net@20% {g[f'{s}|{c}']['net'][1]:.2f})" for c in ['Low','Base','High']])
imp_para=(f"TradeStat shows India imported US${V['ts_total'][3]/1000:.2f} bn of lithium-ion accumulators (HS 85076000) in FY2025-26, up {pct(K['growth']['fy26'],0)}, and US${V['ts_total'][5]/1000:.2f} bn in April-September 2026 alone, {pct(K['growth']['ytd26'],0)} above April-September 2025 (flagged F, treated as provisional). "
 f"Quantity reached {V['qty_mnos']:,.0f} million NOS (+{pct(V['qty_growth'],0)}). China supplied {pct(K['china']['fy26'])} of FY2025-26 value ({pct(K['china']['fy25'],0)} in FY2024-25) and {pct(K['china']['ytd26'])} in April-September 2026; with Hong Kong, {pct(K['chinahk']['fy26'])}. HHI is {K['hhi']['fy26']:,.0f} across all countries. "
 f"Press (Rs {V['bt_fy26']:,.0f} crore) and Koan figures tie to these TradeStat numbers.")
# ---------------- MEMO
d=SimpleDocTemplate('/mnt/user-data/outputs/LiIon_Recommendation_Memo.pdf',pagesize=A4,leftMargin=18*mm,rightMargin=18*mm,topMargin=13*mm,bottomMargin=16*mm)
E=[Paragraph('China or China+1? Li-ion cell imports into Bengaluru',H1),Paragraph('Recommendation memo | Portfolio project #4 (Import) | Data checked 9 December 2026',PS),Spacer(1,4),box(headline),
 Paragraph('What the official data shows',H2),Paragraph(imp_para,P),
 Paragraph("<b>Duty.</b> The 20% rate is the tariff rate, not what a pack-maker pays. Cells imported to make batteries pay 5% BCD (Notification 45/2025-Customs S.No.319/321, end-use condition), extended to 31 March 2028 by Notification 02/2026-Customs. Japanese- and Korean-origin goods in heading 8507 enter at 0% under the India-Japan and India-Korea CEPAs (with proof of origin; both from compiled tables, not the Gazette). ASEAN-origin goods carry 6.0%, above the 5% concession, so ASEAN gives no duty edge today. The EU rate was not found. The India-EU FTA is not signed (expected 16 Dec 2026).",P),
 Paragraph('Imports, landed cost and ranking by origin',H2),tbl(orig_rows,[52*mm,26*mm,16*mm,24*mm,24*mm,14*mm,12*mm]),
 Paragraph(f"Landed index = (CIF x (1 + BCD x (1 + SWS)) + clearance) / China's. Price premia vs China are assumptions anchored to BloombergNEF 2025 (cell US$74/kWh; China pack US$84; Europe +56%). Hong Kong ({pct(hk['sh'][3])}) is a trading hub and is not modelled as an alternative origin.",PS),
 Paragraph('Duty comparison',H2),tbl(duty_rows,[66*mm,18*mm,90*mm]),
 Paragraph('Scenarios x disruption probability (largest shift with net benefit >= 0; net US$/kWh at 20%)',H2),tbl(scen,[56*mm,40*mm,40*mm,38*mm]),
 Paragraph('In Scenario B the China probability is fixed at 100%; Low/Base/High vary only the alternative origins.',PS),
 PageBreak(),
 Paragraph('Why no shift pays',H2),
 Paragraph(f"At Base odds the expected disruption saving on a 20% shift is far below its cost: the two alternatives land {pct(V['dec_altprem'],0)} above China on the shifted volume, while the saving would justify about {pct(V['dec_sunkprem'],0)} even if qualification were already paid. Scenario C (concession lapses to 10%, with Japan and Korea at 0% and ASEAN at 6%) narrows the gap slightly (alternative indices {V['rev_idx1']:.0f} and {V['rev_idx2']:.0f} vs China 100) but a 40% shift still nets {V['rev_net40']:.2f} US$/kWh. The break-even China-disruption probability under Scenario C is {pct(V['rev_pstar'],0)}, i.e. unreachable.",P),
 Image('/home/claude/charts/c4_net.png',width=100*mm,height=54*mm),
 Paragraph('Risks and how the model treats them',H2)]
for t in ["<b>Export controls.</b> Captured in P(disruption) (China 5% / 15% / 30% a year) and a 60-day outage. Assumptions, not forecasts.",
 "<b>Origin proof.</b> Japan's and Korea's 0% and ASEAN's 6% need proof of origin; Japan CEPA claims need the HS 2007 code on the certificate correlated to HS 2022 (CBIC Instruction 19/2023). A Korean-brand cell made in China is Chinese origin.",
 "<b>BIS.</b> Portable sealed secondary lithium cells need CRS registration under IS 16046 (Part 2):2018; included in the qualification cost (US$150,000 per alternative origin per year, assumption).",
 f"<b>FX.</b> The implied rate was Rs {V['fx_fy26']:.1f} per US$ in FY2025-26 and Rs {V['fx_q1']:.1f} in April-June 2026. A weaker rupee lifts every origin's rupee cost equally, so the index is unchanged.",
 "<b>Hong Kong.</b> If Hong Kong shipments are Chinese goods, effective China exposure is the China + Hong Kong share.",
 "<b>Observed prices.</b> Comtrade export unit values (US$/kg) imply premia far above my base case for Japan, Malaysia and the EU, but they mix cells with packs. Used only as a stress case ('Observed'); it does not change the decision."]:
    E.append(Paragraph(t,BUL,bulletText='-'))
E+=[Paragraph('What to do now',H2)]
for t in ["Do not move volume on expected-cost grounds; keep China as the main source.","Pre-qualify one non-China origin so the option exists: Vietnam or Malaysia for cost, South Korea or Japan for resilience (Korea is the largest source after China and Hong Kong, at "+pct(ts['KOREA RP']['sh'][3])+"; Korea and Japan both have 0% duty).","Before 31 Mar 2028 check: renewal of S.No.319/321, the Japan and Korea rates in the Gazette, any amendment to ASEAN entry 1311, and the India-EU FTA schedule."]:
    E.append(Paragraph(t,BUL,bulletText='-'))
E+=[Paragraph('Sources',H2)]
for t in ["TradeStat (Ministry of Commerce), HS 85076000, reports of 8 Dec 2026; ICEGATE tariff enquiry; UN Comtrade official exports 2023-2025.",
 "Notification 45/2025-Customs; Notification 02/2026-Customs; Circular 45/2026-Customs; Notification 46/2011-Customs (ASEAN); compiled tables of Notification 69/2011 to 20/2021 (Japan) and 152/2009 to 2021 (Korea; custada.in); CBIC Instruction 19/2023.",
 "Business Today, 22 Oct 2026; Koan Advisory 2026; BloombergNEF 2025 Battery Price Survey; BIS Scheme II list; European Commission COM(2026) 483 final; Business Standard, 22 Nov 2026."]:
    E.append(Paragraph(t,PS))
d.build(E,onFirstPage=footer,onLaterPages=footer)
# ---------------- REPORT
d=SimpleDocTemplate('/mnt/user-data/outputs/LiIon_Report_Simple.pdf',pagesize=A4,leftMargin=20*mm,rightMargin=20*mm,topMargin=16*mm,bottomMargin=16*mm)
RP=st('rp',10,spaceAfter=4); RB=st('rb',10,leftIndent=10,spaceAfter=2)
top8=sorted(V['ts'],key=lambda r:-r['v'][3])[:8]
R=[Paragraph("China or China+1? Where India's lithium-ion cells come from, and whether to change that",st('t',17,f='Helvetica-Bold',spaceAfter=4)),Paragraph('A plain-language report on portfolio project #4 | Data checked 9 December 2026',PS),Spacer(1,6),
 Paragraph('1. The decision',H2),
 Paragraph(f"A battery-pack maker in Bengaluru buys cells from abroad. Should it buy fewer from China, buy from other countries instead, and accept a higher price for that? Using the official data and my workbook, the answer today is <b>no bulk shift ({rec*100:.0f}%)</b>. Moving 20% of volume to {alt} would cost about US${netA:.2f} per kWh more than the disruption it avoids, at base assumptions. The better move is to pre-qualify one second source so the option is ready.",RP),
 Paragraph('2. What the official data shows',H2)]
for t in [f"<b>Imports surged.</b> India imported US${V['ts_total'][3]/1000:.2f} bn of lithium-ion accumulators in FY2025-26 (+{pct(K['growth']['fy26'],0)}); April-September 2026 reached US${V['ts_total'][5]/1000:.2f} bn, {pct(K['growth']['ytd26'],0)} above the same months of 2025 (provisional). Source: TradeStat.",
 f"<b>China's share rose.</b> {pct(K['china']['fy25'],0)} of value in FY2024-25, {pct(K['china']['fy26'])} in FY2025-26 and {pct(K['china']['ytd26'])} in April-September 2026. Hong Kong adds {pct(hk['sh'][3])}.",
 "<b>Duty is lower than most sites say.</b> Under Notification 45/2025-Customs (24 Oct 2025), extended by Notification 02/2026-Customs (1 Feb 2026), cells bought to make batteries pay 5% basic customs duty, not 20%, until 31 March 2028. Japanese- and Korean-origin goods pay 0% under their trade agreements; ASEAN-origin goods pay 6%, which is higher than 5%.",
 "<b>India-EU trade deal (concluded 27 Jan 2026).</b> Signing is expected on 16 Dec 2026; entry into force is expected in H1 2027. The tariff on cells is not yet known to me."]:
    R.append(Paragraph(t,RB,bulletText='-'))
R+=[Paragraph("3. Where India's cells come from",H2),Image('/home/claude/charts/c1_imports.png',width=150*mm,height=81*mm),Spacer(1,4),Image('/home/claude/charts/c2_shares.png',width=140*mm,height=73.8*mm),
 tbl([['Country','FY2025-26 US$ million','Share']]+[[r['name'],f"{r['v'][3]:,.1f}",pct(r['sh'][3])] for r in top8],[80*mm,45*mm,35*mm],fs=9),Spacer(1,3),
 Paragraph(f"Source: TradeStat. HHI (a 0 to 10,000 concentration score; above 2,500 is highly concentrated) is {K['hhi']['fy26']:,.0f}. Quantities are in NOS (pieces); unit values mix cells and packs, so they are not compared across countries.",PS),
 PageBreak(),
 Paragraph('4. How landed cost compares by country',H2),Image('/home/claude/charts/c3_landed.png',width=150*mm,height=81*mm),
 Paragraph(f"<b>Landed cost</b> is what a cell costs at the Bengaluru factory: price, freight, insurance, customs duty and clearance. GST on imports (IGST, 18%) is left out because the buyer claims it back as input credit. The alternatives land {lo:.0f}% to {hi:.0f}% above China. The price gaps between countries are my assumptions (there is no public price by origin); they are anchored to BloombergNEF's 2025 survey, where packs cost US$84/kWh in China and 56% more in Europe. Japan's and Korea's 0% duty narrow their gaps, but not enough to make them cheaper than China.",RP),
 Paragraph('5. My recommendation',H2),
 tbl([['Item','Result'],['Shift from China by FY2028',f"{rec*100:.0f}% on cost grounds"],['Two alternatives to pre-qualify',f"{alt} (highest origin scores)"],['Cheapest alternatives','Vietnam and Malaysia'],['Average premium on shifted volume',f"{pct(V['dec_altprem'],1)} (a shift pays only below about {pct(V['dec_sunkprem'],1)})"]],[70*mm,100*mm],fs=9),
 Spacer(1,6),Image('/home/claude/charts/c4_net.png',width=140*mm,height=76*mm),PageBreak(),
 Paragraph('6. How the model works',H2),
 Paragraph("The workbook has seven tabs and about 1,000 live formulas; every number in this report is read from it. Steps:",RP),
 Paragraph("<b>Step 1, price.</b> China cell price is estimated as the global cell price (US$74/kWh) scaled by China's pack-to-global pack ratio (84/108). Other origins add an assumed premium (Low/Base/High), plus an 'Observed' stress case from Comtrade export unit values.",RB,bulletText='-'),
 Paragraph("<b>Step 2, landed cost.</b> (Price + freight + insurance) x (1 + duty x (1 + 10% surcharge)) + US$0.80 clearance and inland freight. Duty is the lower of the verified trade-agreement rate and the end-use concession.",RB,bulletText='-'),
 Paragraph("<b>Step 3, risk.</b> Each origin gets a 0 to 100 supply-risk score from four 1-to-5 ratings and a yearly disruption probability.",RB,bulletText='-'),
 Paragraph("<b>Step 4, ranking.</b> Origin score = 35% landed cost + 25% safety + 20% duty advantage + 20% scale (value shipped to India, TradeStat).",RB,bulletText='-'),
 Paragraph("<b>Step 5, decision.</b> For shifts of 0, 20, 30 and 40%, net benefit = expected disruption saving minus extra landed cost minus qualification cost. Losing a large share of supply hurts more than proportionally (exponent 1.5). The recommended shift is the largest one with net benefit at or above zero in Scenario A (Base) and Scenario B (a China shock).",RB,bulletText='-'),
 tbl(scen,[50*mm,40*mm,40*mm,40*mm],fs=9),
 Paragraph('Largest shift with net benefit at or above zero; net in US$ per kWh at a 20% shift. In B, China probability is 100%.',PS),
 Paragraph('7. What would change my mind',H2),
 Paragraph(f"No single tested change does. If the 5% concession lapses (Scenario C, with Japan and Korea at 0% and ASEAN at 6%), a 40% shift still nets {V['rev_net40']:.2f} US$/kWh, and the break-even China-disruption probability is {pct(V['rev_pstar'],0)}, which cannot happen. The call would flip only if (1) a lost kWh of output cost about US${V['dec_revM']:,.0f}, against the US$40 I assumed, or (2) the alternatives landed within about {pct(V['dec_sunkprem'],0)} of China's cost instead of {pct(V['dec_altprem'],0)}. I also re-ran the whole decision in {NRB} price-case settings (Low, Base, High, Observed; FTA rates on and off): the headline stays 0% in {NHEAD0} of them. Only with Low premia and FTA rates on does a certain China outage (Scenario B) make a 40% shift pay (net {LOWB[0]['best_net40']:+.2f} US$/kWh at best); the headline rule also needs it to pay at Base odds, and it does not.",RP),
 Image('/home/claude/charts/c5_score.png',width=140*mm,height=70*mm),
 Paragraph('8. Limits',H2)]
for t in ["No company's real prices or contracts were used. Price gaps, disruption odds, loss per kWh, freight, volume and qualification cost are assumptions with ranges.","TradeStat's F flag (April-September 2026) is not defined in the exports, so those months are treated as provisional; October-December 2026 are not yet available.","Comtrade has no 2024-2025 data for Vietnam and no quantity for Korea, Indonesia and Vietnam; export unit values mix cells and packs.","ASEAN entry 1311 is the 2011 text; the Japan table is a compilation to March 2021 and the Korea table a compilation to 2021, neither checked against the Gazette. The EU rate was not found and is not assumed.","I did not query the DGTR portal; a web search found no Indian anti-dumping case on Li-ion cells.","Not investment or legal advice."]:
    R.append(Paragraph(t,RB,bulletText='-'))
R+=[Paragraph('9. Sources',H2)]
for t in ["TradeStat (tradestat.commerce.gov.in), HS 85076000 reports of 8 Dec 2026; ICEGATE tariff enquiry; UN Comtrade official data.","Notification 45/2025-Customs; Notification 02/2026-Customs; Notification 46/2011-Customs; Notification 69/2011 (Japan) and 152/2009 (Korea) compiled tables; CBIC Instruction 19/2023.","Business Today 22 Oct 2026; Koan Advisory 2026; BloombergNEF 9 Dec 2025; BIS Scheme II; Business Standard 22 Nov 2026; European Commission COM(2026) 483.","Full source log with status of every fact: workbook tab 1_Sources and Source_Log.csv."]:
    R.append(Paragraph(t,PS))
d.build(R,onFirstPage=footer,onLaterPages=footer)
print('pdfs ok')
