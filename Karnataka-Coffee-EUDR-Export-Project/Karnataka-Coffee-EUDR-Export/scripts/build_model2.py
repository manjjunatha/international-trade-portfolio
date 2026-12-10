import json, math, glob, pandas as pd, warnings
warnings.filterwarnings('ignore')
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
R=json.load(open('/home/claude/build/analysis.json'))
OUT='/mnt/user-data/outputs/Coffee_Export_Model.xlsx'
F='Arial'
BLUE=Font(name=F,size=10,color='0000FF'); BLK=Font(name=F,size=10); GRN=Font(name=F,size=10,color='008000'); B=Font(name=F,size=10,bold=True)
H=Font(name=F,size=10,bold=True,color='FFFFFF'); T=Font(name=F,size=14,bold=True); NOTE=Font(name=F,size=9,italic=True,color='555555')
HF=PatternFill('solid',fgColor='1F3864'); YF=PatternFill('solid',fgColor='FFFF00'); RF=PatternFill('solid',fgColor='F8CBAD'); GF=PatternFill('solid',fgColor='E2EFDA')
thin=Side(style='thin',color='BBBBBB'); BD=Border(left=thin,right=thin,top=thin,bottom=thin)
WR=Alignment(wrap_text=True,vertical='top'); TOP=Alignment(vertical='top')
N0='#,##0;(#,##0);-'; N1='#,##0.0'; P1='0.0%;(0.0%);-'; P0='0%'; D0='#,##0'
wb=Workbook(); wb.remove(wb.active)
def sheet(n,w):
    ws=wb.create_sheet(n)
    for i,x in enumerate(w,1): ws.column_dimensions[L(i)].width=x
    ws.sheet_view.showGridLines=False; return ws
def put(ws,r,c,v,font=BLK,fmt=None,fill=None,wrap=False):
    x=ws.cell(r,c,v); x.font=font; x.border=BD; x.alignment=WR if wrap else TOP
    if fmt: x.number_format=fmt
    if fill: x.fill=fill
    return x
def hdr(ws,r,vals,c0=1):
    for i,v in enumerate(vals):
        x=ws.cell(r,c0+i,v); x.font=H; x.fill=HF; x.border=BD; x.alignment=Alignment(wrap_text=True,vertical='center')
def title(ws,t,s=None):
    ws['A1']=t; ws['A1'].font=T
    if s: ws['A2']=s; ws['A2'].font=NOTE
# ---------------- data helpers
eq={ (d['mkt'],d['p'],d['orig']):d for d in []}
Q={};V={}
for d in R['eu_q']: Q[(d['mkt'],d['p'],d['orig'])]=d
for d in R['eu_v']: V[(d['mkt'],d['p'],d['orig'])]=d
def eu(m,p,o,y,val=False):
    d=(V if val else Q).get((m,p,o)); x=None if d is None else d.get(y)
    return None if x is None or (isinstance(x,float) and math.isnan(x)) else x
CO={(c['mkt'],c['orig'],c['year'],c['p']):c for c in R['comtrade_orig']}
CW={(c['mkt'],c['year'],c['p']):c for c in R['comtrade_world']}
def co(m,o,y,p,k):
    c=CO.get((m,o,y,p)); return None if c is None else c[k]
# =============== 3_Market_Data
md=sheet('3_Market_Data',[12,10,8]+[11]*3+[9]+[11,13,11,9]+[11,13,11]*4+[12,10,60])
title(md,'3_Market_Data: imports, India share, unit values, price premium','Blue = input from the source file named in column Z. EU markets in EUR (Eurostat Comext); Russia, USA, Japan in US$ (UN Comtrade). Blank = no trade or not reported.')
put(md,3,1,'Control: minimum competitor tonnes for a unit value to count'); put(md,3,4,100,BLUE,N0,YF)
cols=['Market','Product','Currency','Imports 2023 (t)','Imports 2024 (t)','Imports 2025 (t)','CAGR 23-25','India 2025 (t)','India 2025 (value)','India UV (per t)','India share']
orgs=['Vietnam','Brazil','Uganda','Indonesia']
for o in orgs: cols+= [f'{o} t',f'{o} value',f'{o} UV']
cols+=['Competitor mean UV','India price premium','Source and note']
hdr(md,5,cols); md.row_dimensions[5].height=42
MK=['Italy','Germany','Belgium','Russia','USA','Japan']; PR=['green','soluble']
ROW={}
r=6
for p in PR:
    for m in MK:
        ROW[(m,p)]=r
        put(md,r,1,m); put(md,r,2,'green' if p=='green' else 'soluble')
        eu_m=m in('Italy','Germany','Belgium')
        put(md,r,3,'EUR' if eu_m else 'USD')
        if eu_m:
            for j,y in enumerate(('2023','2024','2025')): put(md,r,4+j,eu(m,p,'World',y),BLUE,N0)
            put(md,r,8,eu(m,p,'India','2025'),BLUE,N0); put(md,r,9,eu(m,p,'India','2025',True),BLUE,N0)
            base=12
            for k,o in enumerate(orgs):
                put(md,r,base+3*k,eu(m,p,o,'2025'),BLUE,N0); put(md,r,base+3*k+1,eu(m,p,o,'2025',True),BLUE,N0)
            src='Eurostat Comext DS-045409 (World includes intra-EU trade); extract 8 Dec 2026'
        elif m=='Russia':
            for j,y in enumerate((2023,2024,2025)):
                s=sum((co('Russia',o,y,p,'t') or 0) for o in ['India','Brazil','Indonesia','Uganda'])
                put(md,r,4+j,round(s,1),BLUE,N0)
            put(md,r,8,co('Russia','India',2025,p,'t'),BLUE,N0); put(md,r,9,co('Russia','India',2025,p,'usd'),BLUE,N0)
            base=12
            for k,o in enumerate(orgs):
                put(md,r,base+3*k,co('Russia',o,2025,p,'t'),BLUE,N0); put(md,r,base+3*k+1,co('Russia',o,2025,p,'usd'),BLUE,N0)
            src='UN Comtrade mirror (origins exporting to Russia). "Imports" = India+Brazil+Indonesia+Uganda only (floor; Vietnam 2024-25 not reported). Russia does not report as importer'
        else:
            for j,y in enumerate((2023,2024,2025)): put(md,r,4+j,(CW.get((m,y,p)) or {}).get('t'),BLUE,N0)
            put(md,r,8,co(m,'India',2025,p,'t'),BLUE,N0); put(md,r,9,co(m,'India',2025,p,'usd'),BLUE,N0)
            base=12
            for k,o in enumerate(orgs):
                put(md,r,base+3*k,co(m,o,2025,p,'t'),BLUE,N0); put(md,r,base+3*k+1,co(m,o,2025,p,'usd'),BLUE,N0)
            src='UN Comtrade: imports from World (reporter '+m+'); origins = exports to '+m+'. Vietnam 2025 not reported to Comtrade'
        put(md,r,7,f'=IF(OR(D{r}="",D{r}=0,F{r}=""),"",(F{r}/D{r})^(1/2)-1)',BLK,P1)
        put(md,r,10,f'=IF(OR(H{r}="",H{r}=0),"",I{r}/H{r})',BLK,N0)
        put(md,r,11,f'=IF(OR(H{r}="",F{r}="",F{r}=0),"",H{r}/F{r})',BLK,P1)
        for k in range(4):
            c=12+3*k; put(md,r,c+2,f'=IF(OR({L(c)}{r}="",{L(c)}{r}<$D$3),"",{L(c+1)}{r}/{L(c)}{r})',BLK,N0)
        put(md,r,24,f'=IFERROR(AVERAGE(N{r},Q{r},T{r},W{r}),"")',BLK,N0)
        put(md,r,25,f'=IF(OR(J{r}="",X{r}=""),"",J{r}/X{r}-1)',BLK,P1)
        put(md,r,26,src,NOTE,wrap=False)
        r+=1
md.freeze_panes='D6'
ws=md; r0=r+1
md.cell(r0,1,'Checks and context').font=B
chk=[('Italy green imports 2025 (t), Il Sole 24 ORE (S)',641234,f"=F{ROW[('Italy','green')]}"),('Italy from India Jan-Sep 2026 (t), EcoModities via Comunicaffe (S)',43200,R['eu_q26'])]
put(md,r0+1,1,'Check 1: Italy green imports 2025, Eurostat vs Il Sole 24 ORE (641,234 t, S)'); put(md,r0+1,6,641234,BLUE,N0); put(md,r0+1,7,f'=F{ROW[("Italy","green")]}/F{r0+1}-1',BLK,'0.00%')
v26=[d['t'] for d in R['eu_q26'] if d['mkt']=='Italy' and d['p']=='green' and d['orig']=='India'][0]
put(md,r0+2,1,'Check 2: Italy from India Jan-Sep 2026 (t), Eurostat vs press (43,200 t, S)'); put(md,r0+2,5,v26,BLUE,N1); put(md,r0+2,6,43200,BLUE,N0); put(md,r0+2,7,f'=E{r0+2}/F{r0+2}-1',BLK,'0.00%')
put(md,r0+3,1,'Check 3: Brazil green to Russia 2025 (US$), Comtrade vs RIA Novosti via Mail.ru (US$459.3 mn, S)'); put(md,r0+3,5,co('Russia','Brazil',2025,'green','usd'),BLUE,N0); put(md,r0+3,6,459300000,BLUE,N0); put(md,r0+3,7,f'=E{r0+3}/F{r0+3}-1',BLK,'0.00%')
# 2026 YTD block
r1=r0+6; md.cell(r1,1,'Eurostat 2026 YTD (Jan-Sep), green coffee, India vs Vietnam').font=B
hdr(md,r1+1,['Market','','','India t','India EUR','India EUR/t','Vietnam t','Vietnam EUR','Vietnam EUR/t','India premium'])
q26={(d['mkt'],d['p'],d['orig']):d['t'] for d in R['eu_q26']}; v26d={(d['mkt'],d['p'],d['orig']):d['eur'] for d in R['eu_v26']}
YTD={}
for i,m in enumerate(['Italy','Germany','Belgium']):
    rr=r1+2+i; YTD[m]=rr; put(md,rr,1,m)
    put(md,rr,4,q26[(m,'green','India')],BLUE,N0); put(md,rr,5,v26d[(m,'green','India')],BLUE,N0); put(md,rr,6,f'=E{rr}/D{rr}',BLK,N0)
    put(md,rr,7,q26[(m,'green','Vietnam')],BLUE,N0); put(md,rr,8,v26d[(m,'green','Vietnam')],BLUE,N0); put(md,rr,9,f'=H{rr}/G{rr}',BLK,N0); put(md,rr,10,f'=F{rr}/I{rr}-1',BLK,P1)
put(md,r1+5,1,'2026 prices fell from 2025 (ICO I-CIP and Pink Sheet figures in 1_Sources, S16). 2025 is the base year; 2026 YTD is shown for trend only (PRD pre-mortem).',NOTE)
MD_ROW=ROW; MD_YTD=YTD
# =============== 2_India_Exports
ie=sheet('2_India_Exports',[38,14,14,14,14,14,50])
title(ie,'2_India_Exports','Primary: DGCI&S TradeStat (Jan-Oct 2026, US$ mn) and UN Comtrade. Secondary (S): Coffee Board figures via press.')
ie['A4']='A. India coffee exports to Italy, Germany and Belgium, Jan-Oct 2026 (TradeStat, commodity "COFFEE", value only; no quantity column in the extract)'; ie['A4'].font=B
hdr(ie,5,['Month','Italy US$ mn','Germany US$ mn','Belgium US$ mn','Total US$ mn'])
mp={'Italy':'(2)','Germany':'','Belgium':'(1)'}
mon={}
for k,f in mp.items():
    fn=glob.glob(f'/home/claude/res/01_India_Exports/TradeStat-Ftspcc-Export-commodity-x-country-monthly{(" "+f) if f else ""}.xlsx')[0]
    d=pd.read_excel(fn,header=None,skiprows=3); d=d[pd.to_numeric(d[0],errors='coerce').notna()]
    mon[k]=[round(float(x),2) for x in d[4]]
months=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct']
for i,mname in enumerate(months):
    rr=6+i; put(ie,rr,1,mname+' 2026')
    for j,k in enumerate(['Italy','Germany','Belgium']): put(ie,rr,2+j,mon[k][i],BLUE,'0.00')
    put(ie,rr,5,f'=SUM(B{rr}:D{rr})',BLK,'0.00')
put(ie,16,1,'Total Jan-Oct 2026',B)
for j in range(4): put(ie,16,2+j,f'=SUM({L(2+j)}6:{L(2+j)}15)',B,'0.00')
put(ie,17,1,'Share of three-market total')
for j in range(3): put(ie,17,2+j,f'={L(2+j)}16/$E$16',BLK,P1)
put(ie,18,1,'Months included'); put(ie,18,2,'=COUNT(B6:B15)',BLK,'0')
ie['A20']='B. Comtrade: exports of India to Russia, USA and Japan (mirror data; tonnes and US$)'; ie['A20'].font=B
hdr(ie,21,['Market | product','2023 t','2024 t','2025 t','2025 US$','2025 US$/t','Note'])
rr=22
for m in ['Russia','USA','Japan']:
    for p in ['green','soluble']:
        put(ie,rr,1,f'{m} | {p}')
        for j,y in enumerate((2023,2024,2025)): put(ie,rr,2+j,co(m,'India',y,p,'t'),BLUE,N0)
        put(ie,rr,5,co(m,'India',2025,p,'usd'),BLUE,N0); put(ie,rr,6,f'=IF(OR(D{rr}="",D{rr}=0),"",E{rr}/D{rr})',BLK,N0)
        rr+=1
put(ie,rr,1,'India-reported data are not in Comtrade for these years; rows are partner (importer) mirror data',NOTE)
rr+=2; ie.cell(rr,1,'C. Coffee Board via press (S), calendar 2025 by destination').font=B
hdr(ie,rr+1,['Destination','Tonnes','Share of total'])
put(ie,rr+2,1,'Total exports 2025'); put(ie,rr+2,2,384000,BLUE,N0); tr=rr+2
for i,(n,vv) in enumerate([('Italy',60668),('Russia',31505),('Germany',28840)]):
    put(ie,rr+3+i,1,n); put(ie,rr+3+i,2,vv,BLUE,N0); put(ie,rr+3+i,3,f'=B{rr+3+i}/$B${tr}',BLK,P1)
put(ie,rr+6,1,'Russia per Comtrade mirror (green+decaf+roasted+soluble)'); put(ie,rr+6,2,round(sum(co('Russia','India',2025,p,'t') or 0 for p in ['green','green_decaf','roasted','soluble']),1),BLUE,N0)
put(ie,rr+6,7,'Gap vs Coffee Board 31,505 t is unresolved: mirror data under-record or press figure differs. Both shown; not mixed.',NOTE)
rr+=9; ie.cell(rr,1,'D. Jan-Jun 2026 (S) and reconciliation flag').font=B
put(ie,rr+1,1,'Total (t)'); put(ie,rr+1,2,255587,BLUE,N0); put(ie,rr+1,3,204265,BLUE,N0); put(ie,rr+1,4,f'=B{rr+1}/C{rr+1}-1',BLK,P1)
put(ie,rr+2,1,'Robusta + Arabica + Instant (t)'); put(ie,rr+2,2,'=126180+44060+89368',BLUE,N0); put(ie,rr+3,1,'Gap vs total'); put(ie,rr+3,2,f'=B{rr+2}/B{rr+1}-1',BLK,'0.00%'); put(ie,rr+3,3,f'=IF(ABS(B{rr+3})<=0.01,"reconciles","DOES NOT reconcile: type split not used")',B)
# =============== 4_Duties_Rules
du=sheet('4_Duties_Rules',[34,18,18,18,26,62,8])
title(du,'4_Duties_Rules','EU: Access2Markets (Germany destination; EU-wide duty), 8 Dec 2026, tariff update 5 Dec 2026. USA: HTS 2026 Rev. 24 and USTR notice. NOT FOUND = not in the files received.')
hdr(du,4,['Product (HS)','India: EU duty now','Vietnam: EU duty now','Brazil: EU duty now','Uganda / Indonesia','Basis (source)','Type'])
rows=[('Green 0901.11',0,0,0,'0% / 0%','Third-country duty 0% for all origins (R2204/99)','P'),
('Roasted 0901.21',0.026,0,0.06,'0% (EBA) / 2.6% (GSP)','Third-country 7.5%. India GSP general arrangements 2.60%; Viet Nam preference 0% (D0753/20); Brazil Mercosur 6.00%; Uganda EBA 0%','P'),
('Soluble 2101.11',0.031,0,0.072,'0% (EBA) / 3.1% (GSP)','Third-country 9%. India GSP general 3.10%; Viet Nam 0%; Brazil Mercosur 7.20%; Uganda EBA 0%','P')]
for i,rw in enumerate(rows):
    rr=5+i; put(du,rr,1,rw[0])
    for j in range(1,4): put(du,rr,1+j,rw[j],BLUE,'0.0%')
    put(du,rr,5,rw[4],BLUE); put(du,rr,6,rw[5],NOTE,wrap=True); put(du,rr,7,rw[6])
    for _c in range(2,6): du.cell(rr,_c).alignment=Alignment(horizontal='center',vertical='top')
    du.row_dimensions[rr].height=40
put(du,8,1,'After India-EU FTA (assumed)'); put(du,8,2,0,BLUE,'0.0%'); put(du,8,6,'Commerce factsheet (27 Jan 2026, p.1): coffee in immediate duty elimination (chapter level). Line-level EU schedule not read: ASSUMPTION that roasted and soluble go to 0%.',NOTE,wrap=True); put(du,8,7,'S'); du.row_dimensions[8].height=40
put(du,9,1,'Germany excise tax (not a duty)'); put(du,9,2,'EUR 2.19 per kg roasted',BLUE); put(du,9,6,'Access2Markets, Germany, revised 1 Oct 2026; VAT 7% on coffee',NOTE); put(du,9,7,'P')
put(du,11,1,'Other markets',B)
hdr(du,12,['Market','Green','Roasted','Soluble','','Basis (source)','Type'])
oth=[('USA (general rate, HTS 2026 Rev. 24)','Free','Free','Free','HTS Ch.9 0901.11.00, 0901.21.00; Ch.21 2101.11.21 (instant, not flavored): general rate Free','P'),
('USA Sec. 301 10% on India (24 Jul 2026)','Exempt','Exempt','Exempt (unflavored)','USTR notice pp.51-52, 55, 61-62; Annex I lines not read','P'),
('USA proposed 25% (25 Nov 2026), not in force','Unconfirmed','Unconfirmed','Unconfirmed','USTR press release 25 Nov 2026; comments due 5 Jan 2027; coffee exemption unverified','P/S'),
('Russia: applied duty','NOT FOUND','NOT FOUND','NOT FOUND','Not in files received','-'),
('Japan: applied duty','NOT FOUND','NOT FOUND','NOT FOUND','Not in files received','-')]
for i,rw in enumerate(oth):
    rr=13+i; put(du,rr,1,rw[0],wrap=True)
    for j in range(3): put(du,rr,2+j,rw[1+j],BLUE if 'NOT' not in rw[1+j] else B,fill=RF if 'NOT' in rw[1+j] else None)
    put(du,rr,6,rw[4],NOTE,wrap=True); put(du,rr,7,rw[5]); du.row_dimensions[rr].height=30
du['A19']='EUDR and rules'; du['A19'].font=B
hdr(du,20,['Item','Value','','','','Source','Type'])
eu_rules=[('Large and medium operators apply','30 Dec 2026','Reg. (EU) 2025/2650','P'),('Micro and small operators apply','30 Jun 2027','Reg. (EU) 2025/2650','P'),
('Green and roasted coffee (0901)','In scope from 30 Dec 2026','Reg. (EU) 2023/1115 Annex I','P'),('Soluble coffee (2101 11 00)','In scope from 30 Dec 2027','Delegated Reg. (EU) 2026/2102 (compliance-firm summaries; OJ text not read)','S'),
('India country risk','Low; checks on 1% of operators','Impl. Reg. (EU) 2025/1093; EC Green Forum','S'),('2026 review','No reopening; est. 75% lower compliance cost','EC press release IP/26/941 (4 May 2026)','P'),
('Who files the due-diligence statement','First EU operator placing on market (importer)','Reg. (EU) 2025/2650','S'),('MRL and labelling rules','NOT FOUND','-','-')]
for i,(a,b_,c_,t_) in enumerate(eu_rules):
    rr=21+i; put(du,rr,1,a,wrap=True); put(du,rr,2,b_,BLUE,wrap=True); du.merge_cells(f'B{rr}:E{rr}'); put(du,rr,6,c_,NOTE,wrap=True); put(du,rr,7,t_); du.row_dimensions[rr].height=30
wb.save('/home/claude/build/stage1.xlsx')
json.dump({'MD_ROW':{f'{k[0]}|{k[1]}':v for k,v in MD_ROW.items()},'YTD':MD_YTD},open('/home/claude/build/rows.json','w'))
print('stage1 ok',MD_ROW)
