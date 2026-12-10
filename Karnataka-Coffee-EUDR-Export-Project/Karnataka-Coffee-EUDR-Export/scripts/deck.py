import sys; sys.path.insert(0,'/home/claude/build')
from common import *
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
NAVY=RGBColor(0x1F,0x38,0x64); BROWN=RGBColor(0x6F,0x4E,0x37); AMB=RGBColor(0xD9,0x8E,0x04); GREY=RGBColor(0x55,0x55,0x55); LIGHT=RGBColor(0xF2,0xF2,0xF2); WHITE=RGBColor(255,255,255); TEAL=RGBColor(0x2E,0x8B,0x8B); CREAM=RGBColor(0xFF,0xF4,0xD6)
prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
blank=prs.slide_layouts[6]
def tb(sl,x,y,w,h,text,size=16,bold=False,color=GREY,align=PP_ALIGN.LEFT,anchor=MSO_ANCHOR.TOP):
    s=sl.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=s.text_frame; tf.word_wrap=True; tf.vertical_anchor=anchor
    tf.margin_left=tf.margin_right=Inches(0.05); tf.margin_top=tf.margin_bottom=Inches(0.03)
    paras=text if isinstance(text,list) else [text]
    for i,t in enumerate(paras):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.alignment=align
        r=p.add_run(); r.text=t; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=color; r.font.name='Arial'
        p.space_after=Pt(6)
    return s
def rect(sl,x,y,w,h,fill,line=None):
    s=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h)); s.fill.solid(); s.fill.fore_color.rgb=fill
    if line: s.line.color.rgb=line
    else: s.line.fill.background()
    s.shadow.inherit=False; return s
def slide(title,sub=None):
    sl=prs.slides.add_slide(blank); rect(sl,0,0,13.333,0.12,NAVY)
    tb(sl,0.6,0.35,12.1,0.8,title,26,True,NAVY)
    if sub: tb(sl,0.6,1.1,12.1,0.5,sub,15,False,GREY)
    n=len(prs.slides); tb(sl,12.2,7.05,0.8,0.3,str(n),11,False,GREY,PP_ALIGN.RIGHT)
    tb(sl,0.6,7.05,10,0.3,'Karnataka coffee, EUDR and markets | data checked 8 Dec 2026 | source: Coffee_Export_Model.xlsx',10,False,GREY)
    return sl
def table(sl,data,x,y,w,colw,size=12,rowh=0.42):
    rows,cols=len(data),len(data[0]); gt=sl.shapes.add_table(rows,cols,Inches(x),Inches(y),Inches(w),Inches(rowh*rows)); t=gt.table
    for j,cw in enumerate(colw): t.columns[j].width=Inches(cw)
    for i,r in enumerate(data):
        t.rows[i].height=Inches(rowh)
        for j,v in enumerate(r):
            c=t.cell(i,j); c.text=''; p=c.text_frame.paragraphs[0]; run=p.add_run(); run.text=str(v); run.font.size=Pt(size); run.font.name='Arial'
            c.margin_left=c.margin_right=Inches(0.06); c.margin_top=c.margin_bottom=Inches(0.03); c.vertical_anchor=MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if i==0: c.fill.fore_color.rgb=NAVY; run.font.color.rgb=WHITE; run.font.bold=True
            else: c.fill.fore_color.rgb=LIGHT if i%2==0 else WHITE; run.font.color.rgb=RGBColor(0x22,0x22,0x22)
    return t
def pic(sl,name,x,y,w): sl.shapes.add_picture(f'/home/claude/build/charts/{name}.png',Inches(x),Inches(y),width=Inches(w))
QQ={(d['mkt'],d['p'],d['orig']):d for d in R['eu_q']}
ch_=lambda m,a,b:QQ[(m,'green','India')][b]/QQ[(m,'green','India')][a]-1
c0,c1,c2=F['eudr_cost']; b0,b1,b2=F['eudr_be']
# 1 title
sl=prs.slides.add_slide(blank); rect(sl,0,0,13.333,7.5,NAVY)
tb(sl,0.9,2.0,11.5,1.6,'EUDR-Ready or Lose Europe?',44,True,WHITE)
tb(sl,0.9,3.4,11.5,1.0,'An export market and product-mix model for Karnataka coffee exporters',24,False,RGBColor(0xDD,0xDD,0xDD))
tb(sl,0.9,5.3,11.5,0.5,'Manjunatha P  |  Portfolio project 3 (Export)  |  Data checked 8 December 2026',16,False,RGBColor(0xDD,0xDD,0xDD))
# 2 decision
sl=slide('Decision: USA, Russia, Germany; stay EUDR-compliant','Scenario A (base). Keep exporting green beans. Source: workbook tab 6_Decision')
cards=[('Top 3 markets',' > '.join(top),f"{top[0]} {sc(top[0])}, {top[1]} {sc(top[1])}, {top[2]} {sc(top[2])}. Russia and Germany are provisional: a duty or price input is missing."),
('Instant shift',f"{F['shift']:.0f}%",f"Instant earns EUR {abs(F['inst_minus'][1]):.2f} less than green per kg of beans at EU prices. It pays only above EUR {F['be_uv']:.2f} per kg; India gets EUR {F['uv_sol_kg']:.2f}."),
('EUDR',f"{F['go_base']} (base)  /  {F['go_high']} (high)",f"EUR {c1:.0f} per tonne at base ({c0:.0f} low, {c2:.0f} high). India's weighted EU premium {p1(F['prem_w'])} vs {F['eudr_be_pct'][1]:.1f}% break-even.")]
for i,(a,b_,c_) in enumerate(cards):
    x=0.6+i*4.15; rect(sl,x,1.9,3.95,4.6,CREAM,AMB)
    tb(sl,x+0.15,2.05,3.65,0.5,a,18,True,BROWN); tb(sl,x+0.15,2.65,3.65,1.3,b_,28 if i!=0 else 24,True,NAVY); tb(sl,x+0.15,4.1,3.65,2.3,c_,14)
# 3 what changed
sl=slide('What changed in 2026','Dated facts that move the decision')
items=[('4 May','EUDR review keeps the law and the 30 Dec 2026 start. About 75% lower compliance cost expected (EC press release IP/26/941).'),
('18 Sep','Instant coffee joins EUDR from 30 Dec 2027, so it is outside the rule in 2027. India is classed low risk.'),
('24 Jul','US 10% tariff on India exempts coffee and unflavored instant. A 25% proposal (25 Nov) is not in force.'),
('16 Dec','India-EU trade deal due to be signed. Coffee in the zero-duty-at-once group (Commerce Ministry, chapter level).')]
for i,(d_,t_) in enumerate(items):
    y=1.8+i*1.25; rect(sl,0.6,y,1.7,1.05,NAVY); tb(sl,0.6,y,1.7,1.05,d_,22,True,WHITE,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE); rect(sl,2.3,y,10.4,1.05,LIGHT); tb(sl,2.45,y,10.1,1.05,t_,16,False,GREY,PP_ALIGN.LEFT,MSO_ANCHOR.MIDDLE)
# 4 method
sl=slide('How I built it: six markets, two products, official data','Green coffee (0901 11) and soluble (2101 11)')
tb(sl,0.6,1.8,6.0,4.8,['Markets: Italy, Germany, Belgium, Russia, USA, Japan','Imports and unit values: Eurostat Comext (EU), UN Comtrade (USA, Japan, Russia mirror)','Duties: Access2Markets (EU), US HTS and USTR notice','India exports Jan-Oct 2026: DGCI&S TradeStat','Prices: ICO and World Bank Pink Sheet'],15)
table(sl,[['Score part','Weight'],['Market size and growth','30%'],['Price: India premium vs competitors','25%'],['Duty and EUDR access','25%'],['India foothold (share)','20%']],7.0,1.9,5.7,[4.2,1.5],14,0.55)
tb(sl,7.0,5.0,5.7,1.6,'Scores are 0-100, min-max within each product, size on a log scale. A missing component is dropped and the rest re-weighted; Coverage shows how much weight had data.',13)
# 5 volume
sl=slide('India sold less green coffee to all three EU markets in 2025','Tonnes of green coffee (0901 11) imported from India, Eurostat Comext')
pic(sl,'india_volume',0.6,1.7,7.6)
tb(sl,8.5,1.8,4.3,4.8,[f"Italy {n0(md[IT]['ind'])} t, {ch_('Italy','2024','2025')*100:+.0f}% on 2024." if False else f"Italy {n0(md[IT]['ind'])} t in 2025.",f"Germany {n0(md[DE]['ind'])} t in 2025.",f"Belgium {n0(md['Belgium|green']['ind'])} t in 2025.",f"India's share: Italy {p1(md[IT]['share'])}, Germany {p1(md[DE]['share'])}.","Italy Jan-Sep 2026 imports from India rose about 10.5% (press analysis of Comext)."],16)
# 6 premium
sl=slide('India earns a price premium over Vietnam in the EU','Unit value of green coffee, India vs Vietnam')
pic(sl,'premium',0.6,1.7,7.6)
tb(sl,8.5,1.8,4.3,4.8,[f"2025: Italy {p1(md[IT]['uv']/md[IT]['vnuv']-1)}, Germany {p1(md[DE]['uv']/md[DE]['vnuv']-1)}, Belgium {p1(md['Belgium|green']['uv']/md['Belgium|green']['vnuv']-1)}.",f"Jan-Sep 2026: Italy {p1(F['ytd']['Italy']['prem'])}, Germany {p1(F['ytd']['Germany']['prem'])}, Belgium {p1(F['ytd']['Belgium']['prem'])}.","Prices fell in 2026 (World Bank: arabica US$7.05/kg in Nov 2026 vs US$8.47 average in 2025).","Part of the premium is quality mix, not only compliance."],16)
# 7 market table
sl=slide('Markets and competitors, 2025','Imports, India share and price versus competitors')
rows=[['Market','Green imports (kt)','India green (kt)','India share','Soluble imports (kt)','India soluble (kt)','Score (rank)']]
for m in ['Italy','Germany','Belgium','Russia','USA','Japan']:
    g=md[f'{m}|green']; s_=md[f'{m}|soluble']; rows.append([m+('*' if m=='Russia' else ''),kt(g['i25']),kt(g['ind']),p1(g['share']),kt(s_['i25']),kt(s_['ind']),f"{sc(m)} ({B[m]['rA']})"])
table(sl,rows,0.6,1.8,12.1,[1.8,1.9,1.8,1.6,1.9,1.7,1.4],14,0.55)
tb(sl,0.6,5.9,12.1,0.9,'EU rows include trade passing through EU ports. *Russia does not report to Comtrade: figure adds India, Brazil, Indonesia and Uganda exports to Russia (a floor).',12)
# 8 ranking
sl=slide(f'Ranking: {top[0]}, {top[1]} and {top[2]} lead','Blended score, Scenario A')
pic(sl,'ranking',0.6,1.7,7.6)
tb(sl,8.5,1.8,4.3,4.8,[f"{top[0]} has full data.",f"{top[1]} lacks a Russian duty; {top[2]} lacks a reliable soluble price premium.",f"Italy ranks {B['Italy']['rA']}th: biggest EU volume but thinnest premium and flat demand.","Japan scores last: India sells only about 200 t of green coffee there."],16)
# 9 duties
sl=slide('Duties: India pays more than Vietnam until the FTA','Roasted and instant. Access2Markets, 8 Dec 2026; US HTS 2026')
table(sl,[['Product','India now','Vietnam','Brazil','India after FTA (assumed)'],['Green 0901 11','0%','0%','0%','0%'],['Roasted 0901 21','2.6% (GSP)','0% (EVFTA)','6.0% (Mercosur)','0%'],['Soluble 2101 11','3.1% (GSP)','0% (EVFTA)','7.2% (Mercosur)','0%'],['USA','Free; Sec. 301 exempt','','',''],['Russia, Japan','Not found','','','']],0.6,1.8,12.1,[2.6,2.4,2.2,2.4,2.5],14,0.6)
tb(sl,0.6,5.6,12.1,1.2,'Third-country duties: roasted 7.5%, soluble 9%. FTA line-level schedule not read: zero duty on roasted and soluble is an assumption. Germany also charges excise tax on roasted coffee (not a duty).',13)
# 10 eudr
sl=slide(f'EUDR costs about EUR {c1:.0f} per tonne at base','The high case is the risk. Hypothetical exporter, assumption ranges')
pic(sl,'eudr',0.6,1.7,7.6)
tb(sl,8.5,1.8,4.3,4.8,[f"Cost per tonne: EUR {c0:.0f} / {c1:.0f} / {c2:.0f} (low / base / high).",f"Break-even premium: EUR {b0:.0f} / {b1:.0f} / {b2:.0f}.",f"India's weighted EU premium: {p1(F['prem_w'])}. Base break-even {F['eudr_be_pct'][1]:.1f}%, high {F['eudr_be_pct'][2]:.1f}%.",f"{F['prem_min_mkt']} fails first at {p1(F['prem_min'])}."],16)
# 11 instant
sl=slide('Instant coffee does not beat green at EU prices: shift 0% for now','EUR per kg of green-bean equivalent')
pic(sl,'instant',0.6,1.7,7.6)
tb(sl,8.5,1.8,4.3,4.8,[f"India's instant sells at EUR {F['uv_sol_kg']:.2f}/kg in Italy, Germany and Belgium.",f"At {F['conv']:.1f} kg of beans per kg of instant and EUR {F['proc']:.2f}/kg processing, it nets EUR {F['inst_net'][1]:.2f} vs EUR {F['uv_green_kg']:.2f} for green.",f"It reverses above EUR {F['be_uv']:.2f}/kg. US and Japan prices are higher but need a currency rate and come from small volumes."],16)
# 12 scenarios & limits
sl=slide('What would change my mind, and the limits','Scenarios and reversal conditions')
table(sl,[['Scenario','What changes','Top 3'],['A Base','EUDR base, US 0%, FTA mid-2027',' > '.join(F['top']['A'])],['B Strict',f"EUDR high, US 25% applies, FTA delayed (USA {sc('USA')} to {B['USA']['B']:.1f})",' > '.join(F['top']['B'])],['C Diluted','EUDR low, US 0%, FTA in force',' > '.join(F['top']['C'])]],0.6,1.7,12.1,[1.8,7.0,3.3],13,0.5)
tb(sl,0.6,3.9,12.1,3.0,[f"EUDR flips to no-go if the weighted EU premium falls below {F['eudr_be_pct'][1]:.1f}% or cost reaches the high case.","Not found: Russian and Japanese duties, MRL rules, Vietnam Comtrade rows for 2024-25.","Assumptions: EUDR cost, buyer cost-sharing, processing cost. Russia and Japan scores are provisional.","Sources: Eurostat Comext, UN Comtrade, TradeStat, Access2Markets, US HTS, USTR notice (23 Jul 2026), ICO, World Bank, USDA."],14)
prs.save('/mnt/user-data/outputs/Coffee_Deck.pptx'); print('saved',len(prs.slides))
