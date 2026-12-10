from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

wb = Workbook()
F = "Arial"
def f(bold=False, color="000000", size=10, italic=False): return Font(name=F, bold=bold, color=color, size=size, italic=italic)
BLUE="0000FF"; GREEN="008000"
hdr_fill = PatternFill("solid", fgColor="1F3A5F"); hdr_font = Font(name=F, bold=True, color="FFFFFF", size=10)
yel = PatternFill("solid", fgColor="FFFF00"); grey = PatternFill("solid", fgColor="EEF2F6"); teal=PatternFill("solid", fgColor="D9EEF0")
thin = Side(style="thin", color="BBBBBB"); box = Border(left=thin,right=thin,top=thin,bottom=thin)
wrap = Alignment(wrap_text=True, vertical="top")
YEARS = list(range(2026, 2035)); YC = [L(3+i) for i in range(9)]  # C..K

def put(ws, ref, val, bold=False, color="000000", fmt=None, fill=None, wrapit=False, italic=False, size=10, border=False, align=None):
    c = ws[ref]; c.value = val; c.font = f(bold, color, size, italic)
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if wrapit: c.alignment = wrap
    if align: c.alignment = align
    if border: c.border = box
    return c
def header(ws, row, labels, start=1):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=start+i, value=t); c.font = hdr_font; c.fill = hdr_fill
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center"); c.border = box
def title(ws, t, sub):
    put(ws, "A1", t, bold=True, size=14, color="1F3A5F"); put(ws, "A2", sub, italic=True, color="555555")

# ---------------- 1_Rules ----------------
R = wb.active; R.title = "1_Rules"
title(R, "1_Rules — CBAM legal and official parameters (hot-rolled flat steel, CN 7208, India origin)",
      "Prepared 8 Dec 2026. Blue = hard-coded from the cited source. Status column says how each value was verified. Not legal advice.")
header(R, 4, ["ID","Parameter","Value","Applies to","Legal instrument / publisher","Provision (article / annex / point)","URL","Verification status (8 Dec 2026)"])
EC_LEG="https://taxation-customs.ec.europa.eu/carbon-border-adjustment-mechanism/cbam-legislation-and-guidance_en"
rows = [
 ("R1","India default value, hot-rolled flat (CN 7208), total (direct) emissions, route C (BF-BOF), before mark-up",4.28,"2026 onward (corrected values apply retroactively from 1 Jan 2026)","Implementing Reg. (EU) 2025/2621 as replaced/corrected by Implementing Reg. (EU) 2026/1740 (published 31 Jul 2026)","Annex I, India table, CN 7208. Since the July 2026 correction the mark-up columns are removed and the mark-up is applied in the CBAM registry","https://eur-lex.europa.eu/eli/reg_impl/2025/2621/oj/eng","CONFIRMED FROM PRIMARY TEXT: OJ L 2026/1740, Annex I, India table, CN 7208 row: direct 4,280 / indirect N/A / total 4,280 / route (C). Annex I opening text confirms the 10/20/30% mark-up on the total-emissions value."),
 ("R2","CBAM benchmark, column B (default benchmark), CN 7208, route C (BF/BOF), tCO2e/t",1.370,"2026 onward","Implementing Reg. (EU) 2025/2620","Annex, point 5, column B; Equation 6 (SEFA = benchmark x CBAM factor x CSCF)","https://eur-lex.europa.eu/eli/reg_impl/2025/2620/oj/eng/pdf","CONFIRMED FROM PRIMARY TEXT: EUR-Lex OJ L 2025/2620, Annex point 5.3 table, CN 7208 row: Column A 0.044; Column B 1.370 (C, BF/BOF), 0.481 (D), 0.072 (E). Equation 6 also read directly. NOTE recital 10: benchmarks are provisional and to be updated for goods imported from 1 Jan 2027."),
 ("R3","Cross-sectoral correction factor (CSCF), 2026-2030",1.00,"2026-2030","Commission Implementing Decision (EU) 2026/1862 (23 Jul 2026)","Sets the uniform CSCF at 100% for each year 2026-2030","https://taxation-customs.ec.europa.eu/carbon-border-adjustment-mechanism/cbam-legislation-and-guidance_en","CONFIRMED FROM PRIMARY TEXT: Implementing Decision (EU) 2026/1862, recital (9): the annual CSCF for 2026 to 2030 should be 100%. 2031-2034 not yet set: see Inputs."),
 ("R4","Official certificate price, Q1 2026 imports (€/tCO2e)",75.36,"Imports 1 Jan-31 Mar 2026","European Commission, Taxation & Customs Union","Price of CBAM certificates page; method in Implementing Reg. (EU) 2025/2548","https://taxation-customs.ec.europa.eu/carbon-border-adjustment-mechanism/price-cbam-certificates_en","CONFIRMED from the Commission price page (PDF supplied): Q1 75.36, publication date 7 April 2026."),
 ("R5","Official certificate price, Q2 2026 (€/tCO2e)",75.28,"Imports 1 Apr-30 Jun 2026","European Commission","As above","https://tulli.fi/en/-/the-second-quarterly-price-of-cbam-certificates-for-2026-has-been-published","CONFIRMED from the Commission price page: Q2 75.28, published 6 July 2026."),
 ("R6","Official certificate price, Q3 2026 (€/tCO2e)",82.32,"Imports 1 Jul-30 Sep 2026","European Commission","As above","https://taxation-customs.ec.europa.eu/carbon-border-adjustment-mechanism/price-cbam-certificates_en","CONFIRMED from the Commission price page: Q3 82.32, published 5 October 2026."),
 ("R7","Official certificate price, Q4 2026 (€/tCO2e)",None,"Imports 1 Oct-31 Dec 2026","European Commission","As above","https://taxation-customs.ec.europa.eu/carbon-border-adjustment-mechanism/price-cbam-certificates_en","NOT YET PUBLISHED. The Commission page lists the Q4 2026 publication date as 4 January 2027. Type it in the yellow cell when published; the model then averages all four quarters."),
 ("R8","Certificate price method","2026: quarterly average of EU ETS auction clearing prices; from 2027: weekly average","2026-2027+","Implementing Reg. (EU) 2025/2548","Calculation and publication of CBAM certificate price","https://eur-lex.europa.eu/eli/reg_impl/2025/2548/oj/eng","Confirmed (DEHSt; EC pages)."),
 ("R9","Certificate sales open / first surrender","Sales from 1 Feb 2027; declaration and surrender for 2026 imports by 30 Sep 2027","2026 imports","Regulation (EU) 2023/956 as amended by Reg. (EU) 2025/2083","Arts. 6, 22, 27a (as amended)","https://www.epa.ie/our-services/licensing/climate-change/eu-carbon-border-adjustment-mechanism/cbam-certificates/","Confirmed (EPA Ireland, national authority; ZeroCarbon; Avask)."),
 ("R10","Carbon price paid in India deductible?","No: India's CCTS is not recognised under Art. 9 (no country recognised as of 12 Oct 2026)","All years","Regulation (EU) 2023/956","Article 9","https://www.orfonline.org/expert-speak/can-india-turn-the-cbam-challenge-into-an-opportunity","Confirmed by ORF, CBAMGuide (12 Oct 2026), C4RB. Deduction set to zero in the model."),
 ("R11","De minimis threshold","50 tonnes/year per importer (all CBAM goods except electricity/hydrogen, combined)","Importer level","Regulation (EU) 2025/2083 (Omnibus)","Amendment to Reg. (EU) 2023/956","https://earth5r.org/guides/cbam-guide-indian-exporters/","Secondary source; not binding for a regular industrial buyer."),
 ("R12","Out-of-quota duty on EU steel imports",0.50,"From 1 Jul 2026","Regulation (EU) 2026/1384 (replaces safeguard 2019/159)","Tariff-rate quota system; out-of-quota duty 50% ad valorem; quota distribution in Implementing Reg. (EU) 2026/1457","https://www.crowell.com/en/insights/client-alerts/eu-steel-overcapacity-regulation-new-permanent-measure-in-force-from-1-july-2026","Confirmed (Crowell; CMS; Legal 500). Not modelled; shown for context."),
]
for i, r in enumerate(rows):
    rr = 5+i
    for j, v in enumerate(r):
        c = R.cell(row=rr, column=1+j, value=v); c.font = f(); c.alignment = wrap; c.border = box
    vc = R.cell(row=rr, column=3)
    if isinstance(r[2], (int,float)) or r[2] is None:
        vc.font = f(color=BLUE, bold=True); vc.number_format = "0.000" if r[0] in("R1","R2") else ("0%" if r[0]=="R12" else "0.00")
        if r[0]=="R3": vc.number_format="0.00"
        if r[0]=="R7": vc.fill = yel
# year schedule
put(R,"A19","Year-by-year schedule (used by 3_Calculator)", bold=True, size=11, color="1F3A5F")
header(R, 20, ["ID","Parameter"]+[str(y) for y in YEARS]+["Source"])
sched = [
 ("S1","Default-value mark-up (default case only)",[0.10,0.20,0.30,0.30,0.30,0.30,0.30,0.30,0.30],"Annex I of Implementing Reg. (EU) 2026/1740 (read from the published text): iron and steel mark-up 10% for 2026, 20% for 2027, 30% for 2028 onwards, applied to the 'total emissions' default value."),
 ("S2","CBAM factor (share of free allocation still granted)",[0.975,0.95,0.90,0.775,0.515,0.39,0.265,0.14,0.0],"Directive 2003/87/EC Art. 10a(1a) as amended by Directive (EU) 2023/959. Confirmed by McCloskey/OPIS, CBAMGuide, HeavyDeals, Studio Ponchio."),
]
for i,(sid,name,vals,src) in enumerate(sched):
    rr=21+i; put(R,f"A{rr}",sid,border=True); put(R,f"B{rr}",name,wrapit=True,border=True)
    for j,v in enumerate(vals): put(R,f"{YC[j]}{rr}",v,color=BLUE,fmt="0.0%" if sid=="S1" else "0.0%",border=True)
    put(R,f"L{rr}",src,wrapit=True,border=True)
put(R,"A23","S3",border=True); put(R,"B23","Cross-sectoral correction factor (CSCF)",wrapit=True,border=True)
for j in range(9):
    if j<5: put(R,f"{YC[j]}23","=$C$7",fmt="0.0%",border=True)
    else: put(R,f"{YC[j]}23","=2_Inputs_CSCF",border=True)
put(R,"L23","2026-2030: Implementing Decision (EU) 2026/1862 = 100%. 2031-2034: not yet determined; model uses the assumption in 2_Inputs (green = linked from another sheet).",wrapit=True,border=True)
for j in range(5,9): R[f"{YC[j]}23"].value="='2_Inputs'!$C$16"; R[f"{YC[j]}23"].font=f(color=GREEN); R[f"{YC[j]}23"].number_format="0.0%"
for j in range(5): R[f"{YC[j]}23"].number_format="0.0%"
put(R,"A25","Note: Implementing Reg. (EU) 2025/2547 (embedded-emissions methods), 2025/2546 (verification) and Delegated Reg. 2025/2551 (accreditation) govern how a verified value is produced; they are not parameters in this model.",italic=True,wrapit=False)
for col,w in zip("ABCDEFGH",[6,46,16,24,34,40,48,52]): R.column_dimensions[col].width=w
for c in "IJKL": R.column_dimensions[c].width=12
R.column_dimensions["L"].width=60
for rr in range(5,17): R.row_dimensions[rr].height=88
R.row_dimensions[21].height=48; R.row_dimensions[22].height=48; R.row_dimensions[23].height=48
R.freeze_panes="C5"

# ---------------- 2_Inputs ----------------
I = wb.create_sheet("2_Inputs")
title(I,"2_Inputs — assumptions and scenario levers","Blue = input you may change. Yellow = key lever. Every assumption shows basis and range. 'Selected' column feeds the model.")
put(I,"A3","Price scenario for 2027+ (1=Low €60, 2=Base €85, 3=High €120, 4=Futures-anchored rising path)",bold=True); put(I,"B3",2,color=BLUE,bold=True,fill=yel,border=True)
put(I,"A4","Verified-intensity scenario (1=Low, 2=Base, 3=High)",bold=True); put(I,"B4",2,color=BLUE,bold=True,fill=yel,border=True)
put(I,"A5","Unit-value scenario (1=Low, 2=Base, 3=High)",bold=True); put(I,"B5",2,color=BLUE,bold=True,fill=yel,border=True)
header(I,7,["Parameter","Low","Base","High","Selected","Unit","Type","Basis and source"])
inp = [
 (8,"Verified emissions intensity of the product (PROXY)",2.18,2.42,3.20,"=CHOOSE($B$4,B8,C8,D8)","tCO2e/t","Assumption (proxy)","Company-reported Scope 1+2 tCO2 per tonne of CRUDE steel, FY2024-25 unless stated: ArcelorMittal Nippon Steel India 2.18 (Low: lowest reported); JSW Steel 2.436 (FY25) and 2.423 (FY26 BRSR) = Base (JSW's Vijayanagar works are in Karnataka); Jindal Steel 2.79; SAIL 3.01; Tata Steel Ltd 3.2 standalone / 2.7 consolidated (BRSR; High = 3.20). National average about 2.5 (AMNS: its 2.18 is 14% below the national average; Ministry of Steel 2.54 in 2023-24). Not a CBAM value: CBAM counts DIRECT emissions of the PRODUCT (Reg. 2025/2547 Art. 3), BRSR counts Scope 1+2 for crude steel."),
 (9,"Certificate price, 2027 onward (flat scenarios)",60,85,120,"=CHOOSE(MIN($B$3,3),B9,C9,D9)","€/tCO2e","Scenario, not a forecast","Base anchored on ICE Dec-2027 EUA future ~€86 (19 Nov 2026) and ABN AMRO Q4-2026 forecast €86. Low/High = PRD range €60-120; analyst 2030 views run ~€97-149 (ABN AMRO, GMK, BNEF). Selector 4 uses the rising path below."),
 (10,"EU import unit value, Indian hot-rolled coil (CFR)",544,665,720,"=CHOOSE($B$5,B10,C10,D10)","€/t","Market data + assumption","Base = Indian HRC cargoes booked late Nov 2026 at $720-725/t CFR = €663-668/t (Eurometal, Dec 2026); cross-check €660/t CIF Italy (Eurometal, 2 Nov 2026). Official EU customs data (EU Trade Explorer, CN 7208, India, EU27 imports): 2024 €657/t; 2025 €579/t; Jan-Sep 2026 €544/t (Low); Aug-Sep 2026 €685 and €632/t. Base €665 is the current spot level, consistent with the Aug-Sep 2026 customs values. Held constant 2026-2034 (assumption). Customs values lag contracts by months."),
 (11,"Exporter's annual EU shipments of CN 7208",30000,100000,300000,"=C11","tonnes/yr","Assumption","Hypothetical mid-size exporter. Context: India shipped ~806,000 t of CN 7208 to the EU in 2025 and ~713,000 t in Jan-Sep 2026 (EU Trade Explorer, official Eurostat-based data). Replace with the firm's real volume."),
 (12,"Verification cost, per year (one installation)",5000,25000,50000,"=C12","€/yr","Assumption (market estimate)","No official price. Vendors quote €5,000-50,000 per installation (CBAMGuide, Apr 2026 market estimate). Get a quote; a second verification round costs extra."),
 (13,"One-off MRV / data-readiness set-up cost",0,50000,150000,"=C13","€","Assumption","No public price; wide range. Includes metering, data pipeline and pre-verification. Replace with a consultant quote."),
 (14,"Discount rate for NPV",0.08,0.10,0.14,"=C14","%","Assumption","Indian corporate cost-of-capital proxy; tested 8-14%."),
 (15,"Share of CBAM cost the exporter absorbs (base for recommendation)",0.0,0.50,1.0,"=C15","%","Assumption (negotiating position)","0% = buyer bears all; 100% = exporter bears all. 50% = even split. GTRI says the cost is likely to be pushed back to exporters through price."),
 (16,"CSCF applied for 2031-2034 (not yet determined in law)",0.90,1.00,1.00,"=C16","factor","Assumption","Law sets 100% only for 2026-2030. Commission guidance uses 1.0 provisionally for later years. Low 0.90 tests a reduction."),
 (17,"Apply default-value mark-up? (1 = yes, 0 = switch off)",0,1,1,"=C17","switch","Legal rule / switch","Law applies the mark-up. Switch exists only for the sensitivity analysis."),
]
for (r,name,lo,ba,hi,sel,unit,typ,basis) in inp:
    put(I,f"A{r}",name,wrapit=True,border=True)
    fmt = "0.00" if r in(8,16) else ("0%" if r in(14,15) else ("#,##0" if r in (9,10,11,12,13) else "0"))
    if r==8: fmt="0.00"
    if r==9: fmt="#,##0.00"
    for col,v in zip("BCD",(lo,ba,hi)): put(I,f"{col}{r}",v,color=BLUE,fmt=fmt,border=True)
    put(I,f"E{r}",sel,fmt=fmt,bold=True,border=True,fill=teal)
    put(I,f"F{r}",unit,border=True); put(I,f"G{r}",typ,wrapit=True,border=True); put(I,f"H{r}",basis,wrapit=True,border=True)
    I.row_dimensions[r].height=92
I["C8"].fill=yel; I["C9"].fill=yel
put(I,"A19","Price path for selector 4 (€/tCO2e)",bold=True,color="1F3A5F",size=11)
header(I,20,["Item","—"]+[str(y) for y in YEARS])
put(I,"A21","Futures-anchored rising path (assumption)",wrapit=True,border=True); put(I,"B21","",border=True)
path=[None,86,89,92,100,100,100,100,100]
for j,v in enumerate(path): put(I,f"{YC[j]}21",v,color=BLUE,fmt="#,##0.00",border=True)
put(I,"A22","Basis: 2027-2029 rounded from the ICE EUA forward curve (Dec-27 €86.17, Dec-28 €89.17, Dec-29 €92.33; Argus, Aug 2026 sample, and ICE Dec-27 €86.18 on 19 Nov 2026). 2030+ set at €100 = IETA survey average for 2026-2030 (~€100). This is an assumption path, not a forecast.",wrapit=True)
I.merge_cells("A22:K22"); I.row_dimensions[22].height=48
put(I,"A24","2026 price check",bold=True,color="1F3A5F",size=11)
put(I,"A25","2026 price used in model (€/tCO2e): average of the quarterly prices published so far",wrapit=True); put(I,"C25","='3_Calculator'!C5",color=GREEN,fmt="0.00")
put(I,"A26","If Q4 2026 comes in at the Commission-dated estimate of €85.70 (GreenCalculus, 28 Oct 2026; unofficial), the four-quarter average would be:",wrapit=True); put(I,"C26","=AVERAGE('1_Rules'!C8:C10,85.7)",fmt="0.00")
I.row_dimensions[25].height=30; I.row_dimensions[26].height=42
put(I,"A28","Legend: edit only blue cells. Example of expected format: the 2027 shipment volume 100,000 means 100,000 tonnes/year.",italic=True)
for col,w in zip("ABCDEFGH",[52,12,12,12,12,12,20,90]): I.column_dimensions[col].width=w
for c in "IJK": I.column_dimensions[c].width=12
I.freeze_panes="B8"

# ---------------- 3_Calculator ----------------
C = wb.create_sheet("3_Calculator")
title(C,"3_Calculator — CBAM cost per tonne, 2026-2034 (default vs verified)","Certificates(y) = max(0, Embedded(y) − Benchmark × CBAM factor(y) × CSCF(y)); Cost(y) = Certificates(y) × Price(y). Green = linked from another sheet.")
header(C,4,["Line","Item"]+[str(y) for y in YEARS]+["Note"])
lines = [
 (5,"Certificate price (€/tCO2e)","price","#,##0.00"),
 (6,"Default value, India CN 7208 (tCO2e/t)","def","0.000"),
 (7,"Default mark-up","mk","0%"),
 (8,"Embedded emissions, default case (tCO2e/t)","emb_d","0.000"),
 (9,"CBAM benchmark, column B (tCO2e/t)","bm","0.000"),
 (10,"CBAM factor","cf","0.0%"),
 (11,"CSCF","cscf","0.0%"),
 (12,"Free-allocation adjustment (tCO2e/t)","faa","0.000"),
 (13,"Certificates per tonne, DEFAULT case","cert_d","0.000"),
 (14,"CBAM cost per tonne, DEFAULT case (€/t)","cost_d","#,##0"),
 (15,"Embedded emissions, VERIFIED case — PROXY (tCO2e/t)","emb_v","0.000"),
 (16,"Certificates per tonne, VERIFIED case","cert_v","0.000"),
 (17,"CBAM cost per tonne, VERIFIED case (€/t)","cost_v","#,##0"),
 (18,"Saving from verification (€/t)","sav","#,##0"),
 (19,"EU import unit value (€/t)","uv","#,##0"),
 (20,"DEFAULT cost as % of unit value","pct_d","0.0%"),
 (21,"VERIFIED cost as % of unit value","pct_v","0.0%"),
 (22,"Check 1: default certificates = embedded − adjustment (when > 0)","chk1",None),
 (23,"Check 2: verified cost ≤ default cost","chk2",None),
 (24,"Check 3: certificates never negative","chk3",None),
]
for r,name,key,fm in lines:
    put(C,f"A{r}",r-4,border=True); put(C,f"B{r}",name,border=True,wrapit=True,bold=(key in("cost_d","cost_v","sav")))
for j,y in enumerate(YEARS):
    c=YC[j]
    if j==0: put(C,f"{c}5","=IF(ISNUMBER('1_Rules'!C11),AVERAGE('1_Rules'!C8:C11),AVERAGE('1_Rules'!C8:C10))",color=GREEN,fmt="#,##0.00",border=True)
    else: put(C,f"{c}5",f"=IF('2_Inputs'!$B$3=4,'2_Inputs'!{c}21,'2_Inputs'!$E$9)",color=GREEN,fmt="#,##0.00",border=True)
    put(C,f"{c}6","='1_Rules'!$C$5",color=GREEN,fmt="0.000",border=True)
    put(C,f"{c}7",f"='1_Rules'!{c}21*'2_Inputs'!$E$17",color=GREEN,fmt="0%",border=True)
    put(C,f"{c}8",f"={c}6*(1+{c}7)",fmt="0.000",border=True)
    put(C,f"{c}9","='1_Rules'!$C$6",color=GREEN,fmt="0.000",border=True)
    put(C,f"{c}10",f"='1_Rules'!{c}22",color=GREEN,fmt="0.0%",border=True)
    put(C,f"{c}11",f"='1_Rules'!{c}23",color=GREEN,fmt="0.0%",border=True)
    put(C,f"{c}12",f"={c}9*{c}10*{c}11",fmt="0.000",border=True)
    put(C,f"{c}13",f"=MAX(0,{c}8-{c}12)",fmt="0.000",border=True)
    put(C,f"{c}14",f"={c}13*{c}5",fmt="#,##0",bold=True,border=True,fill=grey)
    put(C,f"{c}15","='2_Inputs'!$E$8",color=GREEN,fmt="0.000",border=True)
    put(C,f"{c}16",f"=MAX(0,{c}15-{c}12)",fmt="0.000",border=True)
    put(C,f"{c}17",f"={c}16*{c}5",fmt="#,##0",bold=True,border=True,fill=grey)
    put(C,f"{c}18",f"={c}14-{c}17",fmt="#,##0",bold=True,border=True)
    put(C,f"{c}19","='2_Inputs'!$E$10",color=GREEN,fmt="#,##0",border=True)
    put(C,f"{c}20",f"=IF({c}19>0,{c}14/{c}19,0)",fmt="0.0%",border=True)
    put(C,f"{c}21",f"=IF({c}19>0,{c}17/{c}19,0)",fmt="0.0%",border=True)
    put(C,f"{c}22",f'=IF(ABS({c}13-MAX(0,{c}8-{c}12))<0.000001,"OK","CHECK")',border=True)
    put(C,f"{c}23",f'=IF({c}17<={c}14+0.000001,"OK","CHECK")',border=True)
    put(C,f"{c}24",f'=IF(AND({c}13>=0,{c}16>=0),"OK","CHECK")',border=True)
notes={5:"2026 = average of published quarterly prices (Q4 pending, due 4 Jan 2027). 2027+ = scenario.",
 7:"Applies to default case only.",12:"Same adjustment used in both cases (simplification; see Limitations).",
 15:"PROXY: JSW Scope 1+2 per tonne of crude steel; not a CBAM value.",19:"Constant in real terms (assumption).",
 14:"Importer pays; cost is pushed back through price.",
 }
for r,t in notes.items(): put(C,f"L{r}",t,wrapit=True,italic=True)
put(C,"A26","Overall check (all OK?)",bold=True); put(C,"C26",'=IF(COUNTIF(C22:K24,"OK")=27,"ALL CHECKS OK","REVIEW")',bold=True)
put(C,"A28","Hand check, 2026 default case: (4.28 × 1.10 − 1.370 × 0.975 × 1.00) × price",bold=True)
put(C,"C28","=(4.28*1.1-1.37*0.975*1)*C5",fmt="#,##0.00"); put(C,"D28","← must equal C14",italic=True); put(C,"G28","=IF(ABS(C28-C14)<0.005,\"MATCH\",\"MISMATCH\")",bold=True)
put(C,"A29","Cross-check vs ZeroCarbon engine (published 25 Sep 2026): 2026 default certificates 3.372 t/t; model:",wrapit=False); put(C,"G29","=C13",fmt="0.000")
C.column_dimensions["A"].width=6; C.column_dimensions["B"].width=58
for c in YC: C.column_dimensions[c].width=11
C.column_dimensions["L"].width=60; C.freeze_panes="C5"

# ---------------- 4_Decision ----------------
D = wb.create_sheet("4_Decision")
title(D,"4_Decision — discount, clause and verification economics","Reads 3_Calculator and 2_Inputs. 2027 is the contract year under negotiation.")
put(D,"A4","A. Pass-through scenarios for a 2027 contract (€ per tonne and % of unit value)",bold=True,size=11,color="1F3A5F")
header(D,5,["Scenario","Exporter absorbs","DEFAULT case: cost to exporter (€/t)","DEFAULT: discount % of unit value","VERIFIED case: cost to exporter (€/t)","VERIFIED: discount % of unit value","VERIFIED: net realised price (€/t)"])
sc=[("Buyer bears all","='2_Inputs'!B15"),("Even split (base)","='2_Inputs'!C15"),("Exporter bears all","='2_Inputs'!D15")]
for i,(nm,pt) in enumerate(sc):
    r=6+i
    put(D,f"A{r}",nm,border=True); put(D,f"B{r}",pt,color=GREEN,fmt="0%",border=True)
    put(D,f"C{r}",f"='3_Calculator'!$D$14*B{r}",fmt="#,##0",border=True)
    put(D,f"D{r}",f"=C{r}/'3_Calculator'!$D$19",fmt="0.0%",border=True)
    put(D,f"E{r}",f"='3_Calculator'!$D$17*B{r}",fmt="#,##0",border=True)
    put(D,f"F{r}",f"=E{r}/'3_Calculator'!$D$19",fmt="0.0%",border=True)
    put(D,f"G{r}",f"='3_Calculator'!$D$19-E{r}",fmt="#,##0",border=True)
put(D,"A10","B. Recommendation for 2027 German contracts (selected scenario)",bold=True,size=11,color="1F3A5F")
rec=[(11,"2027 CBAM cost per tonne on verified data (€/t)","='3_Calculator'!D17","#,##0"),
 (12,"2027 CBAM cost per tonne on default values (€/t)","='3_Calculator'!D14","#,##0"),
 (13,"Recommended price discount: absorb base share of VERIFIED-basis cost (€/t)","=E7","#,##0"),
 (14,"Recommended price discount (% of unit value)","=F7","0.0%"),
 (15,"Same discount if only default values are available (% of unit value)","=D7","0.0%"),
 (16,"Price discount at which exporter bears 100% of verified cost (% of unit value)","=F8","0.0%")]
for r,t,fm,nf in rec:
    put(D,f"A{r}",t,border=True,wrapit=True); put(D,f"C{r}",fm,fmt=nf,bold=True,border=True,fill=grey if r in(13,14) else None)
    D.merge_cells(f"A{r}:B{r}")
put(D,"A17","Clause (see memo): discount is a cap-and-collar share of the CBAM cost computed from the Commission's weekly certificate price × (verified embedded emissions − free-allocation adjustment), settled per shipment.",italic=True,wrapit=True)
D.merge_cells("A17:G17"); D.row_dimensions[17].height=32
put(D,"A19","C. Verification NPV (as of Dec 2026; 2027-2034 shipments; 2026 shipments are extra upside)",bold=True,size=11,color="1F3A5F")
header(D,20,["Line","Item"]+[str(y) for y in YEARS[1:]]+["Total / note"])
D.column_dimensions["A"].width=34; D.column_dimensions["B"].width=34
YD=[L(3+i) for i in range(8)]  # C..J = 2027..2034
labs=[(21,"Year index t (2027 = 1)"),(22,"Saving per tonne (€/t)"),(23,"EU tonnes shipped"),(24,"Gross saving (€)"),(25,"Verification cost (€)"),(26,"Net benefit (€)"),(27,"Discount factor"),(28,"Present value (€)")]
for r,t in labs: put(D,f"A{r}",r-20,border=True); put(D,f"B{r}",t,border=True)
for j,c in enumerate(YD):
    calc=L(4+j)  # D..K in calculator
    put(D,f"{c}21",j+1,border=True,fmt="0")
    put(D,f"{c}22",f"='3_Calculator'!{calc}18",color=GREEN,fmt="#,##0",border=True)
    put(D,f"{c}23","='2_Inputs'!$E$11",color=GREEN,fmt="#,##0",border=True)
    put(D,f"{c}24",f"={c}22*{c}23",fmt="#,##0",border=True)
    put(D,f"{c}25","='2_Inputs'!$E$12",color=GREEN,fmt="#,##0",border=True)
    put(D,f"{c}26",f"={c}24-{c}25",fmt="#,##0;(#,##0);-",border=True)
    put(D,f"{c}27",f"=1/(1+'2_Inputs'!$E$14)^{c}21",fmt="0.000",border=True)
    put(D,f"{c}28",f"={c}26*{c}27",fmt="#,##0;(#,##0);-",border=True)
put(D,"K24","=SUM(C24:J24)",fmt="#,##0",bold=True); put(D,"K26","=SUM(C26:J26)",fmt="#,##0",bold=True); put(D,"K28","=SUM(C28:J28)",fmt="#,##0",bold=True)
put(D,"A30","One-off set-up cost (t = 0) (€)",bold=True); put(D,"C30","='2_Inputs'!E13",color=GREEN,fmt="#,##0")
put(D,"A31","Verification NPV (€) = Σ PV − set-up",bold=True); put(D,"C31","=K28-C30",fmt="#,##0;(#,##0);-",bold=True,fill=yel)
put(D,"A32","Breakeven tonnes per year, 2027 (annual cost ÷ saving per tonne)",bold=True); put(D,"C32","=IF(C22>0,C25/C22,0)",fmt="#,##0",bold=True,fill=yel)
put(D,"A33","Breakeven tonnes per year incl. set-up, NPV = 0",bold=True)
put(D,"C33","=IF(SUMPRODUCT(C22:J22,C27:J27)>0,(C30+SUMPRODUCT(C25:J25,C27:J27))/SUMPRODUCT(C22:J22,C27:J27),0)",fmt="#,##0",bold=True,fill=yel)
put(D,"A34","Verification pays at the base volume?",bold=True); put(D,"C34",'=IF(C31>0,"YES","NO")',bold=True)
put(D,"A36","D. Reality checks against outside numbers",bold=True,size=11,color="1F3A5F")
chk=[(37,"GTRI headline (Dec 2025): exporters may cut prices by","15-22%",None),
 (38,"Model: VERIFIED cost % of unit value, 2027","='3_Calculator'!D21","0.0%"),
 (39,"Model: VERIFIED cost % of unit value, 2030","='3_Calculator'!G21","0.0%"),
 (40,"Model: DEFAULT cost % of unit value, 2027","='3_Calculator'!D20","0.0%"),
 (41,"Model: DEFAULT cost % of unit value, 2030","='3_Calculator'!G20","0.0%"),
 (42,"Kallanish range for Indian HRC in 2026: default €222/t; verified €72-170/t. Model 2026 default (€/t)","='3_Calculator'!C14","#,##0"),
 (43,"Model 2026 verified (€/t)","='3_Calculator'!C17","#,##0"),
 (44,"Out-of-quota duty at 50% of unit value (€/t, indicative, customs value ≈ CFR)","='2_Inputs'!E10*'1_Rules'!C16","#,##0")]
for r,t,v,nf in chk:
    put(D,f"A{r}",t,wrapit=True,border=True); D.merge_cells(f"A{r}:B{r}"); put(D,f"C{r}",v,fmt=nf,border=True,bold=True)
    D.row_dimensions[r].height=30
D["C37"].font=f(color=BLUE,bold=True)

put(D,"A35","Of which captured by exporter at base absorption share (€): share × PV of gross savings − PV of costs − set-up",bold=True,wrapit=True); D.merge_cells("A35:B35"); D.row_dimensions[35].height=30
put(D,"C35","=SUMPRODUCT(C24:J24,C27:J27)*'2_Inputs'!E15-SUMPRODUCT(C25:J25,C27:J27)-C30",fmt="#,##0;(#,##0);-",bold=True)
put(D,"D35","Saving accrues first to the EU importer; the exporter keeps only the share it negotiates. The wider value is keeping the order.",italic=True)
put(D,"A45","Indian HRC delivered duty paid (DDP) Spain, early Dec 2026 (€/t) — Eurometal",wrapit=True,border=True); D.merge_cells("A45:B45"); put(D,"C45",800,color=BLUE,fmt="#,##0",border=True,bold=True)
put(D,"A46","Indian HRC CFR bookings late Nov 2026: $720-725 = €663-668 (midpoint €/t) — Eurometal",wrapit=True,border=True); D.merge_cells("A46:B46"); put(D,"C46",665.5,color=BLUE,fmt="#,##0.0",border=True,bold=True)
put(D,"A47","DDP minus CFR spread (€/t): covers CBAM, clearing and inland freight. Compare with model verified cost",wrapit=True,border=True); D.merge_cells("A47:B47"); put(D,"C47","=C45-C46",fmt="#,##0",border=True,bold=True)
put(D,"D47","Spread is closer to the verified-basis cost than to the default-basis cost.",italic=True)
for r in (45,46,47): D.row_dimensions[r].height=30
for c in YD+["K"]: D.column_dimensions[c].width=13
for col,w in zip("CDEFG",[16,16,16,16,16]): D.column_dimensions[col].width=w
D.row_dimensions[5].height=58

# ---------------- 5_Sensitivity ----------------
S = wb.create_sheet("5_Sensitivity")
title(S,"5_Sensitivity — price × intensity grids and switches (2027 contract year)","All cells are live formulas. Free-allocation adjustment and default case use the 2027 parameters in 3_Calculator.")
put(S,"A4","Grid 1: VERIFIED CBAM cost 2027 (€/t) = max(0, intensity − adjustment) × price",bold=True,size=11,color="1F3A5F")
ints=[2.18,2.42,2.79,3.01,3.20]; prs=[60,70,85,100,120]
put(S,"A5","Price (€/tCO2e) ↓ / Intensity →",bold=True,border=True)
for j,v in enumerate(ints): put(S,f"{L(2+j)}5",v,color=BLUE,bold=True,fmt="0.00",border=True,fill=grey)
for i,p in enumerate(prs):
    r=6+i; put(S,f"A{r}",p,color=BLUE,bold=True,fmt="#,##0",border=True,fill=grey)
    for j in range(5): put(S,f"{L(2+j)}{r}",f"=MAX(0,{L(2+j)}$5-'3_Calculator'!$D$12)*$A{r}",fmt="#,##0",border=True)
put(S,"A12","Grid 2: same, as % of unit value (selected unit value)",bold=True,size=11,color="1F3A5F")
put(S,"A13","Price ↓ / Intensity →",bold=True,border=True)
for j,v in enumerate(ints): put(S,f"{L(2+j)}13",f"={L(2+j)}5",fmt="0.00",bold=True,border=True,fill=grey)
for i,p in enumerate(prs):
    r=14+i; put(S,f"A{r}",f"=A{6+i}",fmt="#,##0",bold=True,border=True,fill=grey)
    for j in range(5): put(S,f"{L(2+j)}{r}",f"={L(2+j)}{6+i}/'2_Inputs'!$E$10",fmt="0.0%",border=True)
put(S,"A20","Grid 3: DEFAULT CBAM cost 2027 (€/t) by price and by year-2027 mark-up/CSCF switches",bold=True,size=11,color="1F3A5F")
header(S,21,["Price (€/tCO2e)","Mark-up ON, CSCF 1.0","Mark-up OFF, CSCF 1.0","Mark-up ON, CSCF 0.9","Mark-up OFF, CSCF 0.9"])
for i,p in enumerate(prs):
    r=22+i; put(S,f"A{r}",f"=A{6+i}",fmt="#,##0",bold=True,border=True,fill=grey)
    put(S,f"B{r}",f"=MAX(0,'3_Calculator'!$D$6*(1+'1_Rules'!$D$21)-'3_Calculator'!$D$9*'3_Calculator'!$D$10*1)*$A{r}",fmt="#,##0",border=True)
    put(S,f"C{r}",f"=MAX(0,'3_Calculator'!$D$6-'3_Calculator'!$D$9*'3_Calculator'!$D$10*1)*$A{r}",fmt="#,##0",border=True)
    put(S,f"D{r}",f"=MAX(0,'3_Calculator'!$D$6*(1+'1_Rules'!$D$21)-'3_Calculator'!$D$9*'3_Calculator'!$D$10*0.9)*$A{r}",fmt="#,##0",border=True)
    put(S,f"E{r}",f"=MAX(0,'3_Calculator'!$D$6-'3_Calculator'!$D$9*'3_Calculator'!$D$10*0.9)*$A{r}",fmt="#,##0",border=True)
put(S,"A28","Grid 4: breakeven tonnes per year (2027 saving) by price and annual verification cost",bold=True,size=11,color="1F3A5F")
costs=[5000,25000,50000,100000]
put(S,"A29","Price ↓ / Annual cost (€) →",bold=True,border=True)
for j,v in enumerate(costs): put(S,f"{L(2+j)}29",v,color=BLUE,bold=True,fmt="#,##0",border=True,fill=grey)
for i,p in enumerate(prs):
    r=30+i; put(S,f"A{r}",f"=A{6+i}",fmt="#,##0",bold=True,border=True,fill=grey)
    for j in range(4):
        sav=f"(MAX(0,'3_Calculator'!$D$8-'3_Calculator'!$D$12)-MAX(0,'2_Inputs'!$E$8-'3_Calculator'!$D$12))*$A{r}"
        put(S,f"{L(2+j)}{r}",f"=IF({sav}>0,{L(2+j)}$29/({sav}),0)",fmt="#,##0",border=True)
put(S,"A38","Benchmark sensitivity: the 2026 benchmarks are provisional and due for update from 1 Jan 2027 (Reg. 2025/2620, recital 10). Each 0.10 tCO2/t change in the benchmark changes the 2027 cost per tonne (both cases) by (€):",wrapit=False,italic=True); put(S,"F38","=0.1*'3_Calculator'!D10*'3_Calculator'!D11*'3_Calculator'!D5",fmt="0.0",bold=True)
put(S,"A36","Reading the grids: the 2027 free-allocation adjustment is 1.302 tCO2e/t (1.370 × 0.95). Intensity at or below that gives zero cost; Grid 1 shows how fast cost rises above it.",italic=True)
S.column_dimensions["A"].width=34
for c in "BCDEF": S.column_dimensions[c].width=22

# ---------------- 6_Data ----------------
import pandas as pd
T=wb.create_sheet("6_Data")
title(T,"6_Data — official and company data behind the inputs","All values below were read from the supplied official files (Eurostat Comext extract, EU Trade Explorer, TradeStat, company reports). Blue = hard-coded source value.")
put(T,"A4","A. EU imports of CN 7208 (hot-rolled flat steel) from India by member state, tonnes",bold=True,size=11,color="1F3A5F")
header(T,5,["Reporter","2023 (t)","2024 (t)","2025 (t)","2025 value (€m)","2025 unit value (€/t)","Share of EU 2025 tonnes"])
ms=pd.read_pickle("eu_by_ms.pkl")
order=["EU27","Italy","Belgium","Spain","Denmark","Germany","France","Portugal"]
for i,nm in enumerate(order):
    r=6+i; row=ms.loc[nm]
    put(T,f"A{r}",nm,bold=(nm=="EU27"),border=True)
    for col,key in zip("BCD",["t2023","t2024","t2025"]): put(T,f"{col}{r}",round(float(row[key]),1),color=BLUE,fmt="#,##0",border=True)
    put(T,f"E{r}",round(float(row["EURm2025"]),4),color=BLUE,fmt="#,##0.0##",border=True)
    put(T,f"F{r}",f"=E{r}*1000000/D{r}",fmt="#,##0",border=True)
    put(T,f"G{r}",f"=D{r}/$D$6",fmt="0.0%",border=True)
put(T,"A14","Source: EU Trade Explorer / Eurostat Comext export 'stat.xlsx' (Reporter EU27 and member states, Partner India, product 7208, 2023-2025). Member-state rows sum to the EU27 row. Germany's direct imports were 3,297 t (2023), 16 t (2024), 40 t (2025).",italic=True)
put(T,"A16","B. Latest monthly data, Jan-Sep 2026, tonnes (Eurostat extract ds-059341, updated 13 Nov 2026)",bold=True,size=11,color="1F3A5F")
header(T,17,["Reporter","Jan-Sep 2026 (t)","Jan-Sep 2026 value (€m)","Unit value (€/t)"])
mon=pd.read_pickle("eu_dest_monthly.pkl")
for i,nm in enumerate(["Italy","Belgium","Spain"]):
    r=18+i
    q=mon["IMPORT","QUANTITY_KG",nm].loc["2026-01":"2026-09"].sum()/1000; v=mon["IMPORT","VALUE_EUR",nm].loc["2026-01":"2026-09"].sum()/1e6
    put(T,f"A{r}",nm,border=True); put(T,f"B{r}",round(float(q),0),color=BLUE,fmt="#,##0",border=True); put(T,f"C{r}",round(float(v),1),color=BLUE,fmt="#,##0.0",border=True); put(T,f"D{r}",f"=C{r}*1000000/B{r}",fmt="#,##0",border=True)
put(T,"A22","EU27 total, India, CN 7208 (EU Trade Explorer, Jan-Sep 2026): 713,015 t, €387.9m, €544/t.",italic=True)
put(T,"A24","C. India's own exports of HS 7208, US$ million (TradeStat, Ministry of Commerce, generated 8 Dec 2026)",bold=True,size=11,color="1F3A5F")
header(T,25,["Year","India exports of HS 7208 (US$m)","EU imports from India (€m)","EU as % of India's exports (2025 at ECB 1.1300)"])
put(T,"A26",2023,border=True); put(T,"B26",1999.05,color=BLUE,fmt="#,##0.0",border=True)
put(T,"A27",2024,border=True); put(T,"B27",1578.54,color=BLUE,fmt="#,##0.0",border=True)
put(T,"A28",2025,border=True); put(T,"B28",1240.96,color=BLUE,fmt="#,##0.0",border=True); put(T,"C28","=E6",fmt="#,##0.0",border=True); put(T,"D28","=C28*1.13/B28",fmt="0.0%",border=True)
put(T,"A29","2026 data not yet populated in TradeStat at the time of download. 2025 EUR/USD average 1.1300 (ECB, via Bank of Finland).",italic=True)
put(T,"A31","D. Company-reported emission intensity, Scope 1+2, tCO2 per tonne of crude steel",bold=True,size=11,color="1F3A5F")
header(T,32,["Company","FY2023-24","FY2024-25","FY2025-26","Source file / page"])
comp=[("JSW Steel (consolidated BRSR)",2.44,2.436,2.423,"BRSR FY2024-25 (NSE, 3 Jul 2025); FY26 BRSR (NSE, 2 Jul 2026)"),
("ArcelorMittal Nippon Steel India (GHG intensity, tCO2e/tcs)",2.17,2.18,None,"AMNS Sustainability Report 2025, GRI 305-4"),
("Jindal Steel Limited",2.58,2.79,None,"Jindal Steel FY2024-25 GRI report, Scope 1 and 2 emission intensity table"),
("SAIL",2.90,3.01,None,"SAIL Annual Report 2024-25, BRSR Principle 6 Q7"),
("Tata Steel Ltd, standalone (BRSR)",3.2,3.2,None,"Tata Steel BRSR FY2024-25, Q7 (standalone boundary)"),
("Tata Steel Ltd, consolidated (BRSR)",2.8,2.7,None,"Tata Steel BRSR FY2024-25, Q7 (consolidated boundary)")]
for i,(n,a,b,c,src) in enumerate(comp):
    r=33+i; put(T,f"A{r}",n,border=True,wrapit=True)
    for col,v in zip("BCD",(a,b,c)):
        if v is not None: put(T,f"{col}{r}",v,color=BLUE,fmt="0.00",border=True)
        else: put(T,f"{col}{r}","n/a",border=True)
    put(T,f"E{r}",src,wrapit=True,border=True)
put(T,"A40","Range of reported FY2024-25 actuals (min / max):",bold=True); put(T,"B40","=MIN(C33:C38)",fmt="0.00"); put(T,"C40","=MAX(C33:C38)",fmt="0.00")
put(T,"A41","Boundaries differ (whole company, crude steel, Scope 1+2). They are context for the proxy range, not CBAM values.",italic=True)
for col,w in zip("ABCDEFG",[52,18,18,22,48,20,20]): T.column_dimensions[col].width=w

wb.save("/mnt/user-data/outputs/CBAM_Calculator.xlsx")
print("saved")
