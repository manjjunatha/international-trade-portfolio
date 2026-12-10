exec(open('/home/claude/build/build_model2.py').read().split("wb.save('/home/claude/build/stage1.xlsx')")[0])
SC='5_Scoring'; sc=sheet(SC,[66,13,13,13,13,13,13,13,13,13,13,13,13,12,12,12,12,12,12,12,12,12,12,12,12,12])
title(sc,'5_Scoring: controls, EUDR cost model, instant vs green, market x product scores','Blue on yellow = ASSUMPTION or control (no public benchmark found). Green = linked from another tab. Duty and burden values are percentage points.')
sc['A4']='Controls'; sc['A4'].font=B
ctrl=[('Planning year',2027,'0'),('Access cap: duty + EUDR burden (pct points) at which access score = 0',15,'0'),('Minimum India tonnes for a reliable price score',1000,'#,##0'),
('Weight: market size and growth',0.30,P0),('Weight: price (India premium vs competitors)',0.25,P0),('Weight: duty and EUDR access',0.25,P0),('Weight: India foothold (share)',0.20,P0)]
for i,(a,b_,f_) in enumerate(ctrl):
    put(sc,5+i,1,a); put(sc,5+i,2,b_,BLUE,f_,YF)
put(sc,12,1,'Weights sum (must be 100%)'); put(sc,12,2,'=SUM(B8:B11)',BLK,P0)
hdr(sc,14,['Scenario parameter','A Base','B EUDR strict, FTA delayed','C EUDR diluted','Basis'])
put(sc,15,1,'EUDR cost case (1 = Low, 2 = Base, 3 = High)')
for j,v in enumerate((2,3,1)): put(sc,15,2+j,v,BLUE,'0',YF)
put(sc,16,1,'USA duty on India coffee (pct points)')
for j,v in enumerate((0,25,0)): put(sc,16,2+j,v,BLUE,'0.0',YF)
put(sc,16,5,'A, C: HTS Free and Sec. 301 exempt (P). B: 25% proposal as stress test; coffee exemption unconfirmed',NOTE)
put(sc,17,1,'EU duty on Indian soluble coffee (pct points)')
for j,v in enumerate((0,3.1,0)): put(sc,17,2+j,v,BLUE,'0.0',YF)
put(sc,17,5,'A, C: FTA in force mid-2027 (assumed 0%). B: FTA delayed, GSP 3.1% stays (A2M, P)',NOTE)
put(sc,18,1,'EU duty on Indian green coffee (pct points)')
for j in range(3): put(sc,18,2+j,0,BLUE,'0.0',YF)
put(sc,18,5,'0% for all origins (A2M, P)',NOTE)
sc['A20']='EUDR cost model (EUR; hypothetical exporter, not a real firm)'; sc['A20'].font=B
hdr(sc,21,['Input','Low','Base','High','Basis'])
eud=[('Annual export volume (t)',(1000,1000,1000),N0,'Hypothetical'),('Plots or lots to geolocate',(200,400,800),N0,'ASSUMPTION'),('Geolocation cost per plot (EUR)',(5,10,25),N0,'ASSUMPTION'),
('Due-diligence software and IT per year (EUR)',(3000,6000,12000),N0,'ASSUMPTION'),('Audit and certification per year (EUR)',(2000,5000,10000),N0,'ASSUMPTION'),
('Segregation loss (share of unit value)',(0.005,0.01,0.02),P1,'ASSUMPTION'),('Share of cost the buyer refuses to pay (s)',(0.25,0.5,0.75),P0,'PRD range 25-75%')]
for i,(a,vals,f_,bs) in enumerate(eud):
    put(sc,22+i,1,a)
    for j,v in enumerate(vals): put(sc,22+i,2+j,v,BLUE,f_,YF)
    put(sc,22+i,5,bs,NOTE)
put(sc,29,1,'India green unit value in Italy 2025 (EUR/t)')
for j in range(3): put(sc,29,2+j,f"='3_Market_Data'!$J${MD_ROW[('Italy','green')]}",GRN,N0)
put(sc,30,1,'EUDR cost per tonne (EUR/t)',B); put(sc,31,1,'Break-even premium (EUR/t) = cost / (1 - s)',B); put(sc,32,1,'EUDR cost as pct of unit value (pct points)'); put(sc,33,1,'Break-even premium as pct of unit value (pct points)')
for j in range(3):
    c=L(2+j)
    put(sc,30,2+j,f'=({c}23*{c}24+{c}25+{c}26)/{c}22+{c}27*{c}29',BLK,'#,##0.0')
    put(sc,31,2+j,f'={c}30/(1-{c}28)',BLK,'#,##0.0')
    put(sc,32,2+j,f'={c}30/{c}29*100',BLK,'0.00'); put(sc,33,2+j,f'={c}31/{c}29*100',BLK,'0.00')
put(sc,34,1,'Cost per tonne used in each scenario (EUR/t)')
for j in range(3): put(sc,34,2+j,f'=INDEX($B$30:$D$30,1,{L(2+j)}15)',BLK,'#,##0.0')
hdr(sc,36,['Instant vs green (India to Italy, Germany, Belgium, 2025)','Favourable','Base','Adverse (Scenario B)','Basis'])
put(sc,37,1,'Green unit value, India to IT+DE+BE (EUR/kg)'); put(sc,38,1,'Soluble unit value, India to IT+DE+BE (EUR/kg instant)')
g=MD_ROW
for j in range(3):
    put(sc,37,2+j,f"=SUM('3_Market_Data'!$I${g[('Italy','green')]}:$I${g[('Belgium','green')]})/SUM('3_Market_Data'!$H${g[('Italy','green')]}:$H${g[('Belgium','green')]})/1000",GRN,'0.000')
    put(sc,38,2+j,f"=SUM('3_Market_Data'!$I${g[('Italy','soluble')]}:$I${g[('Belgium','soluble')]})/SUM('3_Market_Data'!$H${g[('Italy','soluble')]}:$H${g[('Belgium','soluble')]})/1000",GRN,'0.000')
put(sc,39,1,'Green-to-instant conversion (kg green per kg instant)')
for j,v in enumerate((2.2,2.6,3.0)): put(sc,39,2+j,v,BLUE,'0.00',YF)
put(sc,39,5,'Base 2.6 = USDA convention (World Markets and Trade, July 2026); Low and High are ASSUMPTIONS',NOTE)
put(sc,40,1,'Processing cost (EUR per kg instant)')
for j,v in enumerate((0.5,1.0,2.0)): put(sc,40,2+j,v,BLUE,'0.00',YF)
put(sc,40,5,'ASSUMPTION; no published benchmark found',NOTE)
put(sc,41,1,'Instant net per kg green-bean equivalent (EUR)',B); put(sc,42,1,'Green per kg (EUR)'); put(sc,43,1,'Instant minus green (EUR per kg green-eq)',B); put(sc,44,1,'Instant margin >= green?')
for j in range(3):
    c=L(2+j)
    put(sc,41,2+j,f'=({c}38-{c}40)/{c}39',BLK,'0.000'); put(sc,42,2+j,f'={c}37',BLK,'0.000'); put(sc,43,2+j,f'={c}41-{c}42',BLK,'0.000;(0.000)'); put(sc,44,2+j,f'=IF({c}43>=0,"YES","NO")',B)
put(sc,45,1,'Recommended shift of volume from green to instant (%)',B); put(sc,45,2,'=IF(AND(C43>=0,D41>=0),30,0)',B,'0"%"',YF)
put(sc,45,5,'PRD rule: highest of 0/10/20/30% where instant >= green in Base and net realisation >= 0 in Scenario B',NOTE)
put(sc,46,1,'Break-even instant unit value, Base (EUR/kg)'); put(sc,46,2,'=C42*C39+C40',BLK,'0.000')
hdr(sc,48,['Market x product scores (0-100)','Product','India t 2025','Imports 2025 (t)','LN size','CAGR 23-25','India price premium','India share','Norm size','Norm CAGR','Size and growth','Price','Foothold','Duty A','Duty B','Duty C','EUDR A','EUDR B','EUDR C','Access A','Access B','Access C','Coverage','Total A','Total B','Total C'])
sc.row_dimensions[48].height=42
SR={}
r=49
for p in PR:
    for m in MK:
        SR[(m,p)]=r; mr=MD_ROW[(m,p)]
        put(sc,r,1,m); put(sc,r,2,p)
        put(sc,r,3,f"=IF('3_Market_Data'!H{mr}=\"\",\"\",'3_Market_Data'!H{mr})",GRN,N0)
        put(sc,r,4,f"='3_Market_Data'!F{mr}",GRN,N0); put(sc,r,5,f'=LN(D{r})',BLK,'0.00')
        put(sc,r,6,f"='3_Market_Data'!G{mr}",GRN,P1)
        put(sc,r,7,f"=IF(OR(C{r}=\"\",C{r}<$B$7),\"\",'3_Market_Data'!Y{mr})",GRN,P1)
        put(sc,r,8,f"='3_Market_Data'!K{mr}",GRN,P1)
        r+=1
rng={'green':(49,54),'soluble':(55,60)}
def norm(col,r,a,b): return f'=IF(OR({col}{r}="",COUNT({col}${a}:{col}${b})<2),"",IF(MAX({col}${a}:{col}${b})=MIN({col}${a}:{col}${b}),50,({col}{r}-MIN({col}${a}:{col}${b}))/(MAX({col}${a}:{col}${b})-MIN({col}${a}:{col}${b}))*100))'
for (m,p),r in SR.items():
    a,b_=rng[p]; eu_m=m in('Italy','Germany','Belgium'); mr=MD_ROW[(m,p)]
    put(sc,r,9,norm('E',r,a,b_),BLK,'0.0'); put(sc,r,10,norm('F',r,a,b_),BLK,'0.0')
    put(sc,r,11,f'=IF(J{r}="",I{r},0.7*I{r}+0.3*J{r})',BLK,'0.0')
    put(sc,r,12,norm('G',r,a,b_),BLK,'0.0'); put(sc,r,13,norm('H',r,a,b_),BLK,'0.0')
    for k,sccol in enumerate(('B','C','D')):
        dc=14+k; ec=17+k; ac=20+k
        if eu_m: d=f'=${sccol}$18' if p=='green' else f'=${sccol}$17'
        elif m=='USA': d=f'=${sccol}$16'
        else: d='NOT FOUND'
        put(sc,r,dc,d,BLK if d.startswith('=') else B,'0.0',None if d.startswith('=') else RF)
        if eu_m:
            e=f"=${sccol}$34/'3_Market_Data'!J{mr}*100" if p=='green' else f"=IF($B$5>=2028,${sccol}$34*$C$39/'3_Market_Data'!J{mr}*100,0)"
        else: e='=0'
        put(sc,r,ec,e,BLK,'0.00')
        put(sc,r,ac,f'=IF(ISNUMBER({L(dc)}{r}),MAX(0,100*(1-({L(dc)}{r}+{L(ec)}{r})/$B$6)),"n/s")',BLK,'0.0')
    put(sc,r,23,f'=($B$8+IF(ISNUMBER(L{r}),$B$9,0)+IF(ISNUMBER(T{r}),$B$10,0)+IF(ISNUMBER(M{r}),$B$11,0))/SUM($B$8:$B$11)',BLK,P0)
    for k,ac in enumerate(('T','U','V')):
        put(sc,r,24+k,f'=($B$8*K{r}+IF(ISNUMBER(L{r}),$B$9*L{r},0)+IF(ISNUMBER({ac}{r}),$B$10*{ac}{r},0)+IF(ISNUMBER(M{r}),$B$11*M{r},0))/($B$8+IF(ISNUMBER(L{r}),$B$9,0)+IF(ISNUMBER({ac}{r}),$B$10,0)+IF(ISNUMBER(M{r}),$B$11,0))',B,'0.0')
sc['A62']='n/s = not scored (data NOT FOUND). Totals re-weight over the components that exist; Coverage shows the share of weight with data. Size is log-scaled; scores are min-max within each product.'; sc['A62'].font=NOTE
sc.freeze_panes='C49'
# =============== 6_Decision
de=sheet('6_Decision',[78,13,13,13,13,13,13,9,9,9,13,40])
title(de,'6_Decision','Built from formulas in 5_Scoring. Coverage below 100% means a market lacks duty or price data and the rank is provisional.')
put(de,4,1,'Soluble share of India exports to RU+US+JP (2025 value, Comtrade)'); put(de,4,2,"=('2_India_Exports'!E23+'2_India_Exports'!E25+'2_India_Exports'!E27)/('2_India_Exports'!E22+'2_India_Exports'!E23+'2_India_Exports'!E24+'2_India_Exports'!E25+'2_India_Exports'!E26+'2_India_Exports'!E27)",GRN,P1)
hdr(de,6,['Market','Green A','Soluble A','Blended A','Blended B','Blended C','Coverage (min)','Rank A','Rank B','Rank C','','Note'])
for i,m in enumerate(MK):
    r=7+i; gr=SR[(m,'green')]; so=SR[(m,'soluble')]
    put(de,r,1,m)
    put(de,r,2,f"='5_Scoring'!X{gr}",GRN,'0.0'); put(de,r,3,f"='5_Scoring'!X{so}",GRN,'0.0')
    put(de,r,4,f"=(1-$B$4)*'5_Scoring'!X{gr}+$B$4*'5_Scoring'!X{so}",BLK,'0.0')
    put(de,r,5,f"=(1-$B$4)*'5_Scoring'!Y{gr}+$B$4*'5_Scoring'!Y{so}",BLK,'0.0')
    put(de,r,6,f"=(1-$B$4)*'5_Scoring'!Z{gr}+$B$4*'5_Scoring'!Z{so}",BLK,'0.0')
    put(de,r,7,f"=MIN('5_Scoring'!W{gr},'5_Scoring'!W{so})",GRN,P0)
    for k,c in enumerate(('D','E','F')): put(de,r,8+k,f'=RANK({c}{r},{c}$7:{c}$12)',B,'0')
    put(de,r,12,f'=IF(G{r}<1,"provisional: missing data","")',NOTE)
hdr(de,14,['Top 3 markets','Scenario A','Scenario B','Scenario C'])
for k in range(3):
    put(de,15+k,1,f'Rank {k+1}')
    for j,c in enumerate(('H','I','J')): put(de,15+k,2+j,f'=INDEX($A$7:$A$12,MATCH({k+1},{c}$7:{c}$12,0))',B)
de['A19']='EUDR'; de['A19'].font=B
put(de,20,1,'EUDR cost per tonne, Low / Base / High (EUR/t)'); put(de,20,2,"=TEXT('5_Scoring'!B30,\"#,##0\")&\" / \"&TEXT('5_Scoring'!C30,\"#,##0\")&\" / \"&TEXT('5_Scoring'!D30,\"#,##0\")",BLK)
put(de,21,1,'Break-even premium, Low / Base / High (EUR/t)'); put(de,21,2,"=TEXT('5_Scoring'!B31,\"#,##0\")&\" / \"&TEXT('5_Scoring'!C31,\"#,##0\")&\" / \"&TEXT('5_Scoring'!D31,\"#,##0\")",BLK)
put(de,22,1,'Break-even premium as pct of unit value, Base'); put(de,22,2,"='5_Scoring'!C33/100",GRN,P1)
g1=MD_ROW[('Italy','green')]; g3=MD_ROW[('Belgium','green')]
put(de,23,1,'India 2025 EU green price premium over competitor mean, volume-weighted (IT, DE, BE)'); put(de,23,2,f"=SUMPRODUCT('3_Market_Data'!H{g1}:H{g3},'3_Market_Data'!Y{g1}:Y{g3})/SUM('3_Market_Data'!H{g1}:H{g3})",GRN,P1)
put(de,24,1,'Lowest single-market premium (the market most at risk)'); put(de,24,2,f"=MIN('3_Market_Data'!Y{g1}:Y{g3})",GRN,P1); put(de,24,3,f"=INDEX('3_Market_Data'!A{g1}:A{g3},MATCH(B24,'3_Market_Data'!Y{g1}:Y{g3},0))",GRN)
put(de,25,1,'EUDR go / no-go, Base cost',B); put(de,25,2,'=IF(B23>=B22,"GO","NO-GO")',B)
put(de,26,1,'EUDR go / no-go, High cost',B); put(de,26,2,"=IF(B23>='5_Scoring'!D33/100,\"GO\",\"NO-GO\")",B)
put(de,27,1,'Rule: GO if India already earns an EU price premium (volume-weighted) that covers the break-even premium. The premium also reflects quality mix, not only compliance. Competitor mean = Vietnam, Brazil, Uganda, Indonesia.',NOTE)
put(de,28,1,'Reversal condition (EUDR)'); put(de,28,2,"=\"Flips to NO-GO if India's weighted EU premium falls below \"&TEXT(B22,\"0.0%\")&\" (Base) or compliance cost reaches the High case (\"&TEXT('5_Scoring'!D33/100,\"0.0%\")&\"); \"&C24&\" is the first market to fail (\"&TEXT(B24,\"0.0%\")&\")\"",BLK,wrap=True); de.merge_cells('B28:L28'); de.row_dimensions[28].height=30
de['A30']='Product mix'; de['A30'].font=B
put(de,31,1,'Recommended shift from green to instant (%)',B); put(de,31,2,"='5_Scoring'!B45/100",GRN,P0)
put(de,32,1,'Instant minus green, Base (EUR per kg green-eq)'); put(de,32,2,"='5_Scoring'!C43",GRN,'0.000;(0.000)')
put(de,33,1,'Reversal condition (instant)'); put(de,33,2,"=\"Instant earns more than green only if its unit value exceeds \"&TEXT('5_Scoring'!B46,\"0.00\")&\" EUR/kg (Base); India now gets \"&TEXT('5_Scoring'!C38,\"0.00\")&\" EUR/kg\"",BLK,wrap=True); de.merge_cells('B33:L33'); de.row_dimensions[33].height=30
de['A35']='Key facts (all linked)'; de['A35'].font=B
kp=[('India share of Italy green imports 2025',f"='3_Market_Data'!K{MD_ROW[('Italy','green')]}",P1),('India share of Germany green imports 2025',f"='3_Market_Data'!K{MD_ROW[('Germany','green')]}",P1),
('India green price premium over Vietnam in Italy, 2025',f"='3_Market_Data'!J{MD_ROW[('Italy','green')]}/'3_Market_Data'!N{MD_ROW[('Italy','green')]}-1",P1),('India green price premium over Vietnam in Germany, 2025',f"='3_Market_Data'!J{MD_ROW[('Germany','green')]}/'3_Market_Data'!N{MD_ROW[('Germany','green')]}-1",P1),('Italy 2026 YTD (Jan-Sep): India premium over Vietnam',f"='3_Market_Data'!J{MD_YTD['Italy']}",P1),
('Germany soluble imports 2025 (t), India share',f"='3_Market_Data'!K{MD_ROW[('Germany','soluble')]}",P1),('Germany soluble imports 2025 (t)',f"='3_Market_Data'!F{MD_ROW[('Germany','soluble')]}",N0)]
for i,(a,f_,fm) in enumerate(kp): put(de,36+i,1,a); put(de,36+i,2,f_,GRN,fm)
# =============== 1_Sources
so_=sheet('1_Sources',[7,44,40,62,8,30])
title(so_,'1_Sources: every source, status and flag','Checked 8 Dec 2026. P = primary document or official dataset; S = secondary; NF = not found in files received.')
hdr(so_,4,['ID','Item','Value / what was used','Source file or document (page)','Type','Status'])
S=[('S1','EU coffee imports 2025 and by origin','2.9 Mt, EUR 18.7 bn; Brazil 1,005,200 t; Vietnam 587,500 t; Uganda 262,400 t','Eurostat news DDN-20261001-1, 1 Oct 2026','P','Used as context'),
('S2','Imports into Italy, Germany, Belgium by origin','Annual 2023-2025, monthly Jan-Sep 2026; 6 HS6 lines; value and quantity','Eurostat Comext DS-045409 (4 identical spreadsheets + csv.gz); parsed in comext_tidy_IT_DE_BE.csv','P','Used (3_Market_Data)'),
('S3','Exports of origins to Russia, USA, Japan','2023-2025 by origin, tonnes and US$','UN Comtrade CSVs 0628 (Russia), 0630_1 (USA), 0633_1 (Japan)','P','Used; Vietnam 2023 only'),
('S4','USA and Japan imports from World','2023-2025, green and soluble','UN Comtrade CSV 0634 (duplicate 0634_1)','P','Used; Russia not reported'),
('S5','India exports to IT, DE, BE Jan-Oct 2026','US$ mn by month (value only)','TradeStat Ftspcc commodity x country (3 files), generated 8 Dec 2026','P','Used (2_India_Exports)'),
('S6','TradeStat Meidb all-countries files (4)','Commodity not named; FY2022-23 and 2024-25 periods','TradeStat Meidb export and import commoditywise','P','NOT USED: commodity unidentified, stale'),
('S7','EU duties by origin and product','Green 0%; roasted 7.5% (India GSP 2.6%, Vietnam 0%, Brazil 6%, EBA 0%); soluble 9% (India 3.1%, Vietnam 0%, Brazil 7.2%)','Access2Markets, 18 PDFs, 8 Dec 2026, tariff update 5 Dec 2026 (page 2-3 each)','P','Used (4_Duties_Rules). Duplicates ignored'),
('S8','Access2Markets trade flow pages','Units unclear (values and kg inconsistent with Eurostat)','Same PDFs, page 5','P','NOT USED'),
('S9','US duty','General rate Free: 0901.11.00, 0901.21.00, 2101.11.21','HTS 2026 Rev. 24 Chapter 9 and Chapter 21 PDFs','P','Used'),
('S10','US Section 301 exemption for coffee','10% on India from 24 Jul 2026; coffee and unflavored instant exempt','USTR Federal Register notice 23 Jul 2026, pp. 9, 26, 51-52, 55, 61-62','P','Used; Annex I lines not read'),
('S11','US proposed 25% tariff','Not in force; comments due 5 Jan 2027','USTR press release 25 Nov 2026','P','Stress test only'),
('S12','EUDR dates and 2026 review','30 Dec 2026 large/medium; 30 Jun 2027 micro/small; no reopening; about 75% lower cost','Reg. (EU) 2025/2650; EC press release IP/26/941','P','Confirmed'),
('S13','Soluble coffee EUDR scope','From 30 Dec 2027','Delegated Reg. (EU) 2026/2102 via compliance-firm summaries; OJ not read','S','Used with flag'),
('S14','India EUDR risk class','Low','Impl. Reg. (EU) 2025/1093 via secondary summaries','S','Used with flag'),
('S15','India-EU FTA coffee','Immediate duty elimination (chapter level); signing scheduled 16 Dec 2026','Commerce factsheet 27 Jan 2026 p.1; ANI 27 Nov 2026','P/S','Line-level schedule not read'),
('S16','Prices','ICO I-CIP Nov 2026 average 246.00 USc/lb; robustas 150.56; other milds 319.71. Pink Sheet 2 Dec 2026: arabica 7.05 and robusta 3.32 US$/kg (Nov)','I-CIP_11.2026.pdf; CMO Pink Sheet December 2026 (dated 2 Dec 2026)','P','Context'),
('S17','Green-to-instant conversion','2.6 kg green per kg soluble','USDA FAS Coffee: World Markets and Trade, July 2026, p.8 note','P','Base case'),
('S18','Coffee Board press figures','2025: 3.84 lakh t; Italy 60,668 t; Russia 31,505 t; Germany 28,840 t','The Organiser, 3 Jan 2026, citing Coffee Board','S','Russia conflicts with Comtrade mirror'),
('S19','Jan-Jun 2026 exports','255,587 t vs 204,265 t','Bizzbuzz / Deccan Herald citing Coffee Board','S','Type split does not reconcile (2_India_Exports D)'),
('S20','Russia, Japan applied duties','NOT FOUND','-','NF','Scored n/s'),
('S21','EUDR compliance cost, buyer cost-sharing, processing cost','NOT FOUND; assumptions with ranges','-','NF','ASSUMPTION'),
('S22','Files not used','Maersk, DHL and DGF terms, local charges, danmar contract, ICO consumption, CBI, Coffee Board annual reports and database PDFs (exporter directory), scanned "coffee stats.pdf"','Research bundle','-','Context only; no figures taken')]
for i,rw in enumerate(S):
    for j,v in enumerate(rw): put(so_,5+i,1+j,v,BLUE if j in(2,3) else BLK,wrap=True,fill=RF if rw[4]=='NF' or 'NOT USED' in rw[5] else None)
so_.freeze_panes='A5'
for _w in wb.worksheets:
    _w.page_setup.orientation='landscape'; _w.page_setup.paperSize=9; _w.sheet_properties.pageSetUpPr.fitToPage=True; _w.page_setup.fitToWidth=1; _w.page_setup.fitToHeight=0
wb._sheets=[wb[n] for n in ['1_Sources','2_India_Exports','3_Market_Data','4_Duties_Rules','5_Scoring','6_Decision']]
wb.save(OUT); print('saved')
