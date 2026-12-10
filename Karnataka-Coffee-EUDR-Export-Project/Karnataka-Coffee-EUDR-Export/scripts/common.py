import json
from facts import load
F=load(); R=json.load(open('/home/claude/build/analysis.json'))
md=F['md']
def n0(x): return f'{x:,.0f}'
def p1(x): return f'{x*100:.1f}%'
def kt(x): return f'{x/1000:,.1f}'
CO={(c['mkt'],c['orig'],c['year'],c['p']):c for c in R['comtrade_orig']}
ru_tot=sum(CO[('Russia','India',2025,p)]['t'] for p in ['green','green_decaf','roasted','soluble'] if ('Russia','India',2025,p) in CO)
top=F['top']['A']; B=F['blend']
sc=lambda m:f"{B[m]['A']:.1f}"
IT,DE,BE='Italy|green','Germany|green','Belgium|green'
inc=lambda m:md[m]['ind']
urls=dict(
 comext='https://ec.europa.eu/eurostat/databrowser/view/ds-045409', comtrade='https://comtradeplus.un.org', tradestat='https://tradestat.commerce.gov.in',
 a2m='https://trade.ec.europa.eu/access-to-markets', hts='https://hts.usitc.gov',
 ustr='https://ustr.gov/sites/default/files/files/Press/Releases/2026/FLIP%20301%20Investigation%20Final%20Action%20FRN%207-23-26%20FINAL.pdf',
 eurostat_news='https://ec.europa.eu/eurostat/web/products-eurostat-news/w/ddn-20261001-1',
 commerce='https://www.commerce.gov.in/wp-content/uploads/2026/01/Factsheet-on-India-EU-trade-deal-27.1.2026.pdf',
 ico='https://ico.org', pink='https://www.worldbank.org/en/research/commodity-markets', usda='https://www.fas.usda.gov/data/coffee-world-markets-and-trade')
