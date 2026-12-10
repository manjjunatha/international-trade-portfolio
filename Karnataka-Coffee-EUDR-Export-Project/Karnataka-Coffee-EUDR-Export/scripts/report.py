import sys; sys.path.insert(0,'/home/claude/build')
src=open('/home/claude/build/memo.py').read().split("doc=SimpleDocTemplate")[0]
exec(src)
from reportlab.platypus import PageBreak, Image
QQ={(d['mkt'],d['p'],d['orig']):d for d in R['eu_q']}
ch_=lambda m,a,b:QQ[(m,'green','India')][b]/QQ[(m,'green','India')][a]-1
body=st('rb2',s=10,l=14.2); h1=st('h1',f='DVB',s=11.5,l=14,c=NAVY,spaceBefore=9,spaceAfter=3); bl=st('bl3',s=10,l=14.2,leftIndent=9,firstLineIndent=-9)
def Pb(t): return Paragraph(t,body)
def Bl(t): return Paragraph('&bull; '+t,bl)
def foot(c,doc):
    c.saveState(); c.setFont('DV',7); c.setFillColor(colors.HexColor('#666666'))
    c.drawString(18*mm,9*mm,'Karnataka coffee after the EU deforestation rule | simple report | data checked 8 Dec 2026'); c.drawRightString(192*mm,9*mm,f'Page {doc.page}'); c.restoreState()
doc=SimpleDocTemplate('/mnt/user-data/outputs/Coffee_Report_Simple.pdf',pagesize=A4,leftMargin=18*mm,rightMargin=18*mm,topMargin=15*mm,bottomMargin=15*mm,title='Coffee Report (simple)',author='Manjunatha P')
E=[]
E.append(Paragraph('Karnataka coffee after the EU deforestation rule: where to sell and what to ship',st('tt',f='DVB',s=16,l=20,c=NAVY)))
E.append(Paragraph('A plain-language report for coffee exporters and students. Data checked on 8 December 2026. All numbers come from the workbook Coffee_Export_Model.xlsx.',small)); E.append(Spacer(1,4))
E.append(Paragraph('1. The decision in one paragraph',h1))
E.append(Pb(f"Three things are changing for Indian coffee at the same time. The EU deforestation rule (EUDR) starts on 30 December 2026, the India-EU trade deal is due to be signed on 16 December, and the US put new tariffs on India in July that, so far, leave coffee alone. I compared six markets (Italy, Germany, Belgium, Russia, the USA and Japan) and two products (green beans and instant coffee) using official trade statistics. The model ranks <b>{top[0]}, {top[1]} and {top[2]}</b> as the top three markets. It says <b>{F['go_base'].lower()}</b> on EUDR at the base cost estimate, because Indian green coffee already sells in the EU at a price premium of about {p1(F['prem_w'])}, which is more than the {F['eudr_be_pct'][1]:.1f}% needed to cover the rule's cost. It says <b>shift {F['shift']:.0f}% to instant coffee for now</b>, because at EU prices a kilogram of beans earns more as green coffee than as instant."))
E.append(Paragraph('2. What changed in 2026',h1))
for x in ["<b>4 May 2026.</b> The European Commission reviewed EUDR and kept the law. Large and medium companies start on 30 December 2026; micro and small ones on 30 June 2027. The Commission expects compliance costs to fall by about 75% from the simplification measures.",
"<b>18 September 2026.</b> Instant (soluble) coffee was added to the rule, but only from 30 December 2027. India is already classed as a low-risk country, which means fewer checks.",
"<b>24 July 2026.</b> The US added a 10% tariff on India, but coffee and unflavored instant coffee are on the exempt list. A higher 25% proposal (25 November) is not in force. The normal US duty on coffee is zero.",
"<b>16 December 2026 (planned).</b> The India-EU trade deal is due to be signed. Coffee is in the group where duties go to zero at once, according to the Commerce Ministry. The exact EU tariff lines were not published in the files I had."]: E.append(Bl(x))
E.append(Paragraph('3. The markets for Karnataka coffee',h1))
E.append(Pb(f"India's three biggest EU markets for green coffee all bought less Indian coffee in 2025. Italy took {n0(md[IT]['ind'])} tonnes ({ch_('Italy','2024','2025')*100:+.0f}% on 2024), Germany {n0(md[DE]['ind'])} tonnes ({ch_('Germany','2024','2025')*100:+.0f}%) and Belgium {n0(md[BE]['ind'])} tonnes ({ch_('Belgium','2024','2025')*100:+.0f}%). Even so, Indian coffee sells for more than Vietnamese coffee: the gap was {p1(md[IT]['uv']/md[IT]['vnuv']-1)} in Italy, {p1(md[DE]['uv']/md[DE]['vnuv']-1)} in Germany and {p1(md['Belgium|green']['uv']/md['Belgium|green']['vnuv']-1)} in Belgium in 2025, and wider in the first nine months of 2026 ({p1(F['ytd']['Italy']['prem'])}, {p1(F['ytd']['Germany']['prem'])} and {p1(F['ytd']['Belgium']['prem'])}). Part of this premium is quality and bean type, not only compliance."))
E.append(Table([[Image('/home/claude/build/charts/india_volume.png',84*mm,42*mm),Image('/home/claude/build/charts/premium.png',84*mm,42*mm)]],colWidths=[87*mm,87*mm]))
rows=[['Market','Green imports 2025 (kt)','India green (kt)','India share','Soluble imports 2025 (kt)','India soluble (kt)','Score (rank)']]
for m in ['Italy','Germany','Belgium','Russia','USA','Japan']:
    g=md[f'{m}|green']; s_=md[f'{m}|soluble']
    rows.append([m+('*' if m=='Russia' else ''),kt(g['i25']),kt(g['ind']),p1(g['share']),kt(s_['i25']),kt(s_['ind']),f"{sc(m)} ({B[m]['rA']})"])
E.append(Spacer(1,3)); E.append(tbl(rows,[26,30,26,22,30,26,24]))
E.append(Paragraph('EU: Eurostat (imports from all countries, including trade inside the EU). USA, Japan: UN Comtrade. *Russia does not report to Comtrade, so its figure adds India, Brazil, Indonesia and Uganda exports to Russia and is a floor.',small))
E.append(Spacer(1,3))
E.append(Pb(f"Outside the EU the picture is different. The USA bought {kt(md['USA|soluble']['i25'])} thousand tonnes of instant coffee in 2025, growing {md['USA|soluble']['cagr']*100:.0f}% a year, and India supplied {n0(md['USA|soluble']['ind'])} tonnes at about US${n0(md['USA|soluble']['uv'])} per tonne. In Russia, India sold {n0(md['Russia|soluble']['ind'])} tonnes of instant coffee, about {md['Russia|soluble']['share']*100:.0f}% of what the four origins I could measure shipped there. Germany is the biggest instant market in the EU ({kt(md['Germany|soluble']['i25'])} thousand tonnes) but India has only {p1(md['Germany|soluble']['share'])} of it."))
E.append(Paragraph('4. What EUDR costs and who pays',h1))
c0,c1,c2=F['eudr_cost']; b0,b1,b2=F['eudr_be']
E.append(Pb(f"EUDR asks the first EU buyer to prove that coffee did not come from recently deforested land. In practice exporters must map each farm plot and keep records. I could not find a published cost per tonne, so I built a model with clearly marked assumptions for a hypothetical exporter shipping 1,000 tonnes a year. Cost per tonne = (plots x mapping cost + software + audit) / volume + loss from keeping lots separate. The result is <b>EUR {c0:.0f}, {c1:.0f} and {c2:.0f} per tonne</b> in the low, base and high cases. Buyers may refuse to pay part of it. If they refuse a share s, the price premium needed to break even is cost / (1 - s): <b>EUR {b0:.0f}, {b1:.0f} and {b2:.0f} per tonne</b> ({F['eudr_be_pct'][0]:.1f}%, {F['eudr_be_pct'][1]:.1f}% and {F['eudr_be_pct'][2]:.1f}% of the unit value)."))

from openpyxl import load_workbook as _lw
_s=_lw('/mnt/user-data/outputs/Coffee_Export_Model.xlsx',data_only=True)['5_Scoring']
_rows=[['EUDR input (hypothetical exporter)','Low','Base','High']]
for r in range(22,29):
    f=(lambda v:f'{v*100:.1f}%' if (isinstance(v,float) and v<1) else f'{v:,.0f}')
    _rows.append([_s.cell(r,1).value]+[f(_s.cell(r,c).value) for c in (2,3,4)])
_rows.append(['Cost per tonne (EUR)']+[f'{F["eudr_cost"][i]:.0f}' for i in range(3)]); _rows.append(['Break-even premium (EUR per tonne)']+[f'{F["eudr_be"][i]:.0f}' for i in range(3)])
E.append(Spacer(1,3)); E.append(tbl(_rows,[84,30,30,30])); E.append(Paragraph('All inputs except volume are assumptions with ranges (no public benchmark found). Source for the formula: project PRD; inputs: 5_Scoring tab.',small)); E.append(Spacer(1,3))
E.append(Image('/home/claude/build/charts/eudr.png',140*mm,70*mm))
E.append(Pb(f"At the base case the premium Indian coffee already earns ({p1(F['prem_w'])}, weighted by volume across Italy, Germany and Belgium) covers the break-even. In the high case it does not. {F['prem_min_mkt']} is the weak spot: its premium over the average competitor was only {p1(F['prem_min'])} in 2025."))
E.append(Paragraph('5. My recommendation',h1))
E.append(Pb(f"<b>Top three markets: {top[0]}, {top[1]}, {top[2]}.</b> {top[0]} has complete data and scored {sc(top[0])}. {top[1]} ({sc(top[1])}) and {top[2]} ({sc(top[2])}) are provisional: I could not find Russia's import duty, and Germany's soluble price premium rests on too little Indian volume. Italy scored {sc('Italy')} and ranks {B['Italy']['rA']}th; it is still India's largest EU customer by volume, but its price premium is the thinnest and its demand is flat."))
E.append(Image('/home/claude/build/charts/ranking.png',140*mm,70*mm))
E.append(Pb(f"<b>Instant coffee: shift {F['shift']:.0f}% for now.</b> One kilogram of Indian instant sells to Italy, Germany and Belgium for about EUR {F['uv_sol_kg']:.2f}. Using the USDA convention of {F['conv']:.1f} kg of green beans per kg of instant and an assumed processing cost of EUR {F['proc']:.2f} per kg, that is EUR {F['inst_net'][1]:.2f} per kg of beans, against EUR {F['uv_green_kg']:.2f} for selling the beans green. Instant would pay only above EUR {F['be_uv']:.2f} per kg. US and Japanese prices are higher but come from small Indian volumes and need a currency conversion that was not in my files."))
E.append(Image('/home/claude/build/charts/instant.png',140*mm,70*mm))
E.append(Pb(f"<b>EUDR: {F['go_base']} at the base cost, {F['go_high']} at the high cost.</b> Staying compliant in the EU makes sense as long as the premium holds."))
E.append(Paragraph('Scenarios',h1))
E.append(tbl([['Scenario','What changes','Top 3'],['A Base','EUDR base cost, US duty 0%, FTA in force mid-2027',' > '.join(F['top']['A'])],['B Strict',f"EUDR high cost, US 25% proposal applies to coffee, FTA delayed. The USA score falls from {sc('USA')} to {B['USA']['B']:.1f}",' > '.join(F['top']['B'])],['C Diluted','EUDR low cost, US 0%, FTA in force',' > '.join(F['top']['C'])]],[24,110,40]))
E.append(Paragraph('6. What would change my mind',h1))
for x in [f"The weighted EU premium falls below {F['eudr_be_pct'][1]:.1f}%, or EUDR cost reaches the high case ({F['eudr_be_pct'][2]:.1f}% of unit value): EUDR becomes a no-go.",
f"India's EU instant price rises above EUR {F['be_uv']:.2f} per kg (it is EUR {F['uv_sol_kg']:.2f} now): move some volume to instant.",
"The US 25% proposal turns out to cover coffee: the USA drops to second behind Russia (Scenario B).",
"Russia's or Japan's import duty turns out to be high, or payments to Russia become impractical: both rankings would fall. I did not find data on either."]: E.append(Bl(x))
E.append(Paragraph('7. Limits',h1))
for x in ["Costs of EUDR, buyer cost-sharing and instant processing are assumptions with ranges, not measured values.",
"Russia's imports, Vietnam's 2024-25 exports and the Russian and Japanese duties were not available. The Russian and Japanese scores are provisional.",
"Unit-value comparisons mix bean types (arabica and robusta) and qualities. Italy, Germany and Belgium figures include trade passing through the EU's ports.",
"The Coffee Board's press figure for India's 2025 coffee to Russia (31,505 t) is about twice the Comtrade mirror figure and I could not reconcile them."]: E.append(Bl(x))
E.append(Paragraph('8. Sources',h1))
E.append(Paragraph(f"Eurostat Comext DS-045409 ({urls['comext']}); UN Comtrade ({urls['comtrade']}); DGCI&amp;S TradeStat ({urls['tradestat']}); Access2Markets duty pages, 8 Dec 2026 ({urls['a2m']}); US HTS 2026 Rev. 24 ({urls['hts']}); USTR notice, 23 Jul 2026 ({urls['ustr']}); Eurostat news, 1 Oct 2026 ({urls['eurostat_news']}); Commerce Ministry factsheet, 27 Jan 2026 ({urls['commerce']}); ICO indicator prices, Nov 2026 ({urls['ico']}); World Bank Pink Sheet, Dec 2026 ({urls['pink']}); USDA World Markets and Trade, Jul 2026 ({urls['usda']}); European Commission press release IP/26/941, 4 May 2026.",small))
doc.build(E,onFirstPage=foot,onLaterPages=foot)
