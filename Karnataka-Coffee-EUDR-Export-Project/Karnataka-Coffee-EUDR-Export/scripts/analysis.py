import pandas as pd, json, glob, warnings
warnings.filterwarnings('ignore')
U='/mnt/user-data/uploads/'
R={}
# ---------- Eurostat (tidy from 4 identical spreadsheets)
t=pd.read_csv('/home/claude/build/comext_tidy.csv')
rep={'Belgi':'Belgium','Germa':'Germany','Italy':'Italy'}
t['mkt']=t.reporter.str[:5].map(rep)
pmap={'All countries of the world':'World','Brazil':'Brazil','India':'India','Uganda':'Uganda'}
def pm(x):
    for k,v in {'All countries':'World','Brazil':'Brazil','India':'India','Indonesia':'Indonesia','Uganda':'Uganda','Viet':'Vietnam'}.items():
        if x.startswith(k): return v
t['orig']=t.partner.map(pm)
prod={'Coffee (excl. roasted and decaffeinated)':'green','Decaffeinated coffee (excl. roasted)':'green_decaf','Roasted coffee (excl. decaffeinated)':'roasted','Roasted, decaffeinated coffee':'roasted_decaf','Extracts, essences and concentrates, of coffee':'soluble'}
t['p']=t['product'].map(prod)
t=t[t.p.notna()]
A=t[t.period.isin(['2023','2024','2025'])]
q=A[A.indicator=='QUANTITY_IN_100KG'].pivot_table(index=['mkt','p','orig'],columns='period',values='value',aggfunc='sum')/10
v=A[A.indicator=='VALUE_IN_EUROS'].pivot_table(index=['mkt','p','orig'],columns='period',values='value',aggfunc='sum')
# 2026 YTD Jan-Sep (monthly)
M=t[t.period.str.match(r'^2026-0[1-9]$')]
q26=M[M.indicator=='QUANTITY_IN_100KG'].groupby(['mkt','p','orig']).value.sum()/10
v26=M[M.indicator=='VALUE_IN_EUROS'].groupby(['mkt','p','orig']).value.sum()
# same-period 2025 Jan-Sep not available (annual only) -> not computed
R['eu_q']=q.round(1).reset_index().to_dict('records'); R['eu_v']=v.round(0).reset_index().to_dict('records')
R['eu_q26']=q26.round(1).reset_index().rename(columns={'value':'t'}).to_dict('records'); R['eu_v26']=v26.round(0).reset_index().rename(columns={'value':'eur'}).to_dict('records')
# ---------- Comtrade
def load(f):
    d=pd.read_csv(U+f,low_memory=False); d=d[d.cmdCode!='TOTAL']; return d
parts={'Russia':load('UNComtrade-trade-statistics-official-CAHS-20261208-0628.csv'),'USA':load('UNComtrade-trade-statistics-official-CAHS-20261208-0630_1.csv'),'Japan':load('UNComtrade-trade-statistics-official-CAHS-20261208-0633_1.csv')}
cm=[]
cmap={90111:'green',90121:'roasted',210111:'soluble',90112:'green_decaf',90122:'roasted_decaf'}
for mk,d in parts.items():
    d=d[d.flowDesc=='Export'].copy(); d['p']=d.cmdCode.astype(int).map(cmap)
    g=d.groupby(['reporterDesc','refYear','p']).agg(kg=('netWgt','sum'),usd=('primaryValue','sum')).reset_index()
    for _,r in g.iterrows(): cm.append(dict(mkt=mk,orig=r.reporterDesc,year=int(r.refYear),p=r.p,t=round(r.kg/1000,1),usd=round(r.usd,0)))
R['comtrade_orig']=cm
tot=load('UNComtrade-trade-statistics-official-CAHS-20261208-0634.csv'); tot['p']=tot.cmdCode.astype(int).map(cmap)
gt=tot.groupby(['reporterDesc','refYear','p']).agg(kg=('netWgt','sum'),usd=('primaryValue','sum')).reset_index()
R['comtrade_world']=[dict(mkt=r.reporterDesc,year=int(r.refYear),p=r.p,t=round(r.kg/1000,1),usd=round(r.usd,0)) for _,r in gt.iterrows()]
# ---------- TradeStat Jan-Oct 2026
ts={}
for k,f in {'Belgium':'(1)','Italy':'(2)','Germany':''}.items():
    fn=glob.glob(f'/home/claude/res/01_India_Exports/TradeStat-Ftspcc-Export-commodity-x-country-monthly{(" "+f) if f else ""}.xlsx')[0]
    d=pd.read_excel(fn,header=None,skiprows=3); d=d[pd.to_numeric(d[0],errors='coerce').notna()]
    ts[k]=dict(usd_mn=round(float(d[4].astype(float).sum()),2),rs_cr=round(float(d[3].astype(float).sum()),2),months=len(d))
R['tradestat_2026_jan_oct']=ts
json.dump(R,open('/home/claude/build/analysis.json','w'),indent=1,default=str)
# ------------- print key checks
pd.set_option('display.width',200)
for m in ['Italy','Germany','Belgium']:
    print('\n',m,'green 2025: World t',round(q.loc[(m,'green','World'),'2025']), 'India',round(q.loc[(m,'green','India'),'2025']),'share %.1f%%'%(100*q.loc[(m,'green','India'),'2025']/q.loc[(m,'green','World'),'2025']),
      '| CAGR23-25 World %.1f%%'%(100*((q.loc[(m,'green','World'),'2025']/q.loc[(m,'green','World'),'2023'])**.5-1)))
    for o in ['India','Vietnam','Brazil','Uganda','Indonesia']:
        uv=v.loc[(m,'green',o),'2025']/q.loc[(m,'green',o),'2025']
        print('   ',o.ljust(10),'UV25 EUR/t %.0f'%uv, ' 2026YTD t %.0f'%q26.get((m,'green',o),float('nan')), 'UV26 %.0f'%(v26[(m,'green',o)]/q26[(m,'green',o)]))
    s=(m,'soluble','India'); print('   soluble India t 2023-25',[round(x) for x in q.loc[s]], 'World soluble 2025',round(q.loc[(m,'soluble','World'),'2025']))
print('\nTradeStat',ts)
for mk in ['Russia','USA','Japan']:
    x=[c for c in cm if c['mkt']==mk and c['year']==2025 and c['orig']=='India']
    print(mk,'India 2025',[(c['p'],c['t']) for c in x])
w=[c for c in R['comtrade_world'] if c['year'] in (2023,2025)]
print([ (c['mkt'],c['year'],c['p'],c['t']) for c in w if c['p'] in('green','soluble')])
