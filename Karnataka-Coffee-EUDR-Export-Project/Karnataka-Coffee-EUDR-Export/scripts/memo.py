import sys; sys.path.insert(0,'/home/claude/build')
from common import *
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import PageBreak, SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, KeepTogether
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
pdfmetrics.registerFont(TTFont('DV','/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf')); pdfmetrics.registerFont(TTFont('DVB','/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'))
NAVY=colors.HexColor('#1F3864'); AMB=colors.HexColor('#D98E04'); LG=colors.HexColor('#F2F2F2'); BR=colors.HexColor('#6F4E37')
st=lambda n,**k: ParagraphStyle(n,fontName=k.pop('f','DV'),fontSize=k.pop('s',8),leading=k.pop('l',10.2),textColor=k.pop('c',colors.black),**k)
body=st('b'); h=st('h',f='DVB',s=9.6,l=12,c=NAVY,spaceBefore=5,spaceAfter=2); small=st('sm',s=6.6,l=8.2,c=colors.HexColor('#444')); cell=st('c',s=7.3,l=9); cellb=st('cb',f='DVB',s=7.3,l=9,c=colors.white)
def P(t,s=body): return Paragraph(t,s)
def tbl(data,widths,hdr=True,zebra=True,extra=None):
    d=[[Paragraph(str(c),cellb if (hdr and i==0) else cell) for c in r] for i,r in enumerate(data)]
    t=Table(d,colWidths=[w*mm for w in widths],repeatRows=1)
    sty=[('GRID',(0,0),(-1,-1),0.3,colors.HexColor('#BBBBBB')),('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),3),('RIGHTPADDING',(0,0),(-1,-1),3),('TOPPADDING',(0,0),(-1,-1),2),('BOTTOMPADDING',(0,0),(-1,-1),2)]
    if hdr: sty.append(('BACKGROUND',(0,0),(-1,0),NAVY))
    if zebra:
        for i in range(1,len(data)):
            if i%2==0: sty.append(('BACKGROUND',(0,i),(-1,i),LG))
    t.setStyle(TableStyle(sty+(extra or []))); return t
def footer(c,doc):
    c.saveState(); c.setFont('DV',6.5); c.setFillColor(colors.HexColor('#666666'))
    c.drawString(15*mm,8*mm,'Karnataka coffee: EUDR and market recommendation | data checked 8 Dec 2026 | workbook: Coffee_Export_Model.xlsx'); c.drawRightString(195*mm,8*mm,f'Page {doc.page}'); c.restoreState()
doc=SimpleDocTemplate('/mnt/user-data/outputs/Coffee_Recommendation_Memo.pdf',pagesize=A4,leftMargin=15*mm,rightMargin=15*mm,topMargin=12*mm,bottomMargin=13*mm,title='Coffee Recommendation Memo',author='Manjunatha P')
E=[]
E.append(P('EUDR-Ready or Lose Europe? Recommendation for Karnataka coffee exporters',st('t',f='DVB',s=13,l=16,c=NAVY)))
E.append(P(f'Decision memo, 8 December 2026. Prepared from Eurostat, UN Comtrade, DGCI&amp;S TradeStat, Access2Markets, US HTS and USTR documents. Scenario A (base) unless stated.',small)); E.append(Spacer(1,3))
c0,c1,c2=F['eudr_cost']; b0,b1,b2=F['eudr_be']
rec=[[P('<b>RECOMMENDATION</b>',st('rb',f='DVB',s=8.5,c=colors.white)),''],
[P('<b>Top 3 markets</b>'),P(f"<b>1. {top[0]}</b> (score {sc(top[0])}, full data) &nbsp; <b>2. {top[1]}</b> ({sc(top[1])}, provisional: Russian duty not found) &nbsp; <b>3. {top[2]}</b> ({sc(top[2])}, provisional: no reliable soluble price premium). Italy ranks {B['Italy']['rA']}th ({sc('Italy')}) although it is India's largest EU volume ({n0(md[IT]['ind'])} t in 2025).")],
[P('<b>Instant-coffee shift</b>'),P(f"<b>{F['shift']:.0f}%</b> for now. At EU prices instant earns EUR {abs(F['inst_minus'][1]):.2f} per kg of green-bean equivalent <i>less</i> than green (EUR {F['inst_net'][1]:.2f} vs {F['uv_green_kg']:.2f}). Instant pays only above EUR {F['be_uv']:.2f}/kg; India gets EUR {F['uv_sol_kg']:.2f}/kg.")],
[P('<b>EUDR go / no-go</b>'),P(f"<b>{F['go_base']} at Base cost, {F['go_high']} at High cost.</b> EUDR costs EUR {c0:.0f} / {c1:.0f} / {c2:.0f} per tonne (low / base / high, assumptions). The break-even premium is EUR {b0:.0f} / {b1:.0f} / {b2:.0f}, or {F['eudr_be_pct'][1]:.1f}% of unit value at Base. India's volume-weighted EU premium over competitors is {p1(F['prem_w'])}.")],
[P('<b>What reverses the call</b>'),P(f"EUDR turns to NO-GO if India's weighted EU premium falls below {F['eudr_be_pct'][1]:.1f}% or compliance cost reaches the High case ({F['eudr_be_pct'][2]:.1f}% of unit value); {F['prem_min_mkt']} fails first ({p1(F['prem_min'])}). The instant call reverses if India's EU instant price passes EUR {F['be_uv']:.2f}/kg.")]]
t=Table([[c if not isinstance(c,str) else c for c in r] for r in rec],colWidths=[34*mm,146*mm])
t.setStyle(TableStyle([('SPAN',(0,0),(1,0)),('BACKGROUND',(0,0),(-1,0),NAVY),('BOX',(0,0),(-1,-1),0.8,NAVY),('INNERGRID',(0,1),(-1,-1),0.3,colors.HexColor('#CCCCCC')),('BACKGROUND',(0,1),(0,-1),colors.HexColor('#FFF4D6')),('VALIGN',(0,0),(-1,-1),'TOP'),('TOPPADDING',(0,0),(-1,-1),3),('BOTTOMPADDING',(0,0),(-1,-1),3)]))
E+= [t]
E.append(P('What changed in 2026',h))
ch=[f"<b>4 May:</b> the Commission's EUDR review kept the law and the 30 Dec 2026 start for large and medium operators (micro and small: 30 Jun 2027), and estimates about 75% lower compliance cost (EC press release IP/26/941).",
"<b>18 Sep (in force):</b> soluble coffee (2101 11) joins EUDR scope from 30 Dec 2027, so instant coffee is outside EUDR in 2027 only (Delegated Reg. 2026/2102; compliance-firm summaries, OJ text not read). India is classed low risk (Reg. 2025/1093).",
f"<b>24 Jul:</b> the US put a 10% Section 301 duty on India, but coffee and unflavored instant are exempt (USTR notice pp. 51-52, 55, 61-62). A 25% proposal of 25 Nov is not in force. US general duty on coffee is Free (HTS 2026).",
"<b>FTA:</b> signing is scheduled for 16 Dec 2026 (Brussels), entry into force in H1 2027 per the EU ambassador. Coffee is in the immediate-elimination group at chapter level (Commerce factsheet p.1); line-level schedule not read.",
f"<b>Russia:</b> second-largest destination for India's coffee in 2025 (31,505 t, Coffee Board via press). Comtrade mirror data record {n0(ru_tot)} t; the gap is unresolved and both are shown."]
for x in ch: E.append(P('&bull; '+x,st('bl',leftIndent=7,firstLineIndent=-7)))
E.append(P('Markets and competitors, 2025 (green coffee 0901 11 and soluble 2101 11)',h))
rows=[['Market','Green imports (kt)','India (kt)','India share','India price vs competitor mean','Soluble imports (kt)','India soluble (kt)','Score (rank)']]
for m in ['Italy','Germany','Belgium','Russia','USA','Japan']:
    g=md[f'{m}|green']; s_=md[f'{m}|soluble']
    pr=lambda x:'n/a' if x is None else f'{x*100:+.0f}%'
    rows.append([m+('*' if m=='Russia' else ''),kt(g['i25']),kt(g['ind']),p1(g['share']),pr(g['prem']),kt(s_['i25']),kt(s_['ind']),f"{sc(m)} ({B[m]['rA']})"])
E.append(tbl(rows,[22,24,18,20,34,26,22,22]))
E.append(P('EU rows: Eurostat Comext (imports from the world, including intra-EU trade). USA, Japan: Comtrade imports from the world. *Russia does not report to Comtrade: the figure is the sum of India, Brazil, Indonesia and Uganda exports to Russia (a floor). Competitor mean = Vietnam, Brazil, Uganda, Indonesia (EU) or the same origins as reported to Comtrade; origins under 100 t are excluded. Russia price is mirror data.',small))
E.append(Spacer(1,2))
E.append(P('Duties on India versus competitors',h))
dut=[['Product (HS)','India now','Vietnam','Brazil','India after FTA (assumed)','Source'],
['Green 0901 11','0%','0%','0%','0%','Access2Markets, 8 Dec 2026'],
['Roasted 0901 21','2.6% (GSP)','0% (EVFTA)','6.0% (Mercosur)','0%','Third-country duty 7.5%'],
['Soluble 2101 11','3.1% (GSP)','0% (EVFTA)','7.2% (Mercosur)','0%','Third-country duty 9%'],
['USA','Free; Sec. 301 exempt','','','','HTS 2026 Rev. 24; USTR notice'],
['Russia, Japan','Not found','','','','Not in the files received']]
E.append(tbl(dut,[28,28,24,26,34,40]))
E.append(PageBreak())
E.append(KeepTogether([P('Ranking and EUDR cost',h),Table([[Image('/home/claude/build/charts/ranking.png',90*mm,45*mm),Image('/home/claude/build/charts/eudr.png',90*mm,45*mm)]],colWidths=[90*mm,90*mm])]))
E.append(P('Scenarios (top 3 by blended score)',h))
scn=[['Scenario','What changes','Top 3'],
['A Base',f"EUDR Base cost; US duty 0%; FTA in force mid-2027 (soluble duty 0%)",' > '.join(F['top']['A'])],
['B Strict',f"EUDR High cost; US 25% proposal applied; FTA delayed (soluble duty 3.1%). USA falls from {sc('USA')} to {B['USA']['B']:.1f}",' > '.join(F['top']['B'])],
['C Diluted','EUDR Low cost; US 0%; FTA in force',' > '.join(F['top']['C'])]]
E.append(tbl(scn,[22,118,40]))
E.append(P('Risks and limits',h))
for x in ["<b>EUDR enforcement:</b> the first EU buyer files the due-diligence statement, but will pass geolocation and traceability needs back to exporters. Cost figures are assumptions: no public per-tonne benchmark was found.",
f"<b>Price volatility:</b> arabica averaged US$8.47/kg in 2025 and US$7.05/kg in Nov 2026; robusta US$4.86 and US$3.32 (World Bank Pink Sheet, 2 Dec 2026). India's EU premium over Vietnam was {p1(md[IT]['uv']/md[IT]['vnuv']-1)} in Italy in 2025 and {p1(F['ytd']['Italy']['prem'])} in Jan-Sep 2026.",
"<b>Not found:</b> Russian and Japanese import duties, MRL rules, Russia payment-channel data, Vietnam Comtrade rows for 2024-25. Russia and Japan scores are provisional. Premiums also reflect quality mix, not only compliance."]:
    E.append(P('&bull; '+x,st('bl2',leftIndent=7,firstLineIndent=-7)))
E.append(P('Sources',h))
E.append(P(f"Eurostat Comext DS-045409 ({urls['comext']}); UN Comtrade ({urls['comtrade']}); DGCI&amp;S TradeStat ({urls['tradestat']}); Access2Markets ({urls['a2m']}); US HTS ({urls['hts']}); USTR Federal Register notice 23 Jul 2026 ({urls['ustr']}); Eurostat news 1 Oct 2026 ({urls['eurostat_news']}); Commerce factsheet 27 Jan 2026 ({urls['commerce']}); ICO I-CIP Nov 2026 ({urls['ico']}); World Bank Pink Sheet Dec 2026 ({urls['pink']}); USDA Coffee: World Markets and Trade, Jul 2026 ({urls['usda']}).",small))
doc.build(E,onFirstPage=footer,onLaterPages=footer)
