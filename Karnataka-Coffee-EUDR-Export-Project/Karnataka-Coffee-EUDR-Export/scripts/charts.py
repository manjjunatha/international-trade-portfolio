import json, matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt
from facts import load
F=load(); R=json.load(open('/home/claude/build/analysis.json'))
NAVY='#1F3864'; BROWN='#6F4E37'; TEAL='#2E8B8B'; AMB='#D98E04'; GREY='#8C8C8C'; LIGHT='#E7E6E6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':11,'axes.spines.top':False,'axes.spines.right':False,'axes.edgecolor':'#555','axes.titleweight':'bold'})
def save(fig,n): fig.savefig(f'/home/claude/build/charts/{n}.png',dpi=200,bbox_inches='tight',facecolor='white'); plt.close(fig)
# 1 ranking
mk=sorted(F['blend'],key=lambda k:-F['blend'][k]['A'])
fig,ax=plt.subplots(figsize=(7.2,3.6))
vals=[F['blend'][k]['A'] for k in mk]; cov=[F['blend'][k]['cov'] for k in mk]
bars=ax.barh(mk[::-1],vals[::-1],color=[NAVY if c==1 else AMB for c in cov[::-1]],height=0.62)
for b,v,c in zip(bars,vals[::-1],cov[::-1]):
    ax.text(v+1,b.get_y()+b.get_height()/2,f'{v:.1f}'+('' if c==1 else '  (provisional)'),va='center',fontsize=10)
ax.set_xlim(0,100); ax.set_xlabel('Blended market score, Scenario A (0-100)'); ax.set_title('Market ranking: USA, Russia and Germany lead',loc='left')
from matplotlib.patches import Patch
ax.legend(handles=[Patch(color=NAVY,label='Full data'),Patch(color=AMB,label='Provisional (a score component not found)')],loc='upper center',bbox_to_anchor=(0.5,-0.2),ncol=2,frameon=False,fontsize=9)
save(fig,'ranking')
# 2 India volume to EU3
Q={(d['mkt'],d['p'],d['orig']):d for d in R['eu_q']}
fig,ax=plt.subplots(figsize=(7.2,3.6)); import numpy as np
x=np.arange(3); w=0.26
for i,y in enumerate(('2023','2024','2025')):
    v=[Q[(m,'green','India')][y]/1000 for m in ('Italy','Germany','Belgium')]
    bb=ax.bar(x+(i-1)*w,v,w,color=[GREY,TEAL,NAVY][i],label=y)
    for b,vv in zip(bb,v): ax.text(b.get_x()+b.get_width()/2,vv+0.8,f'{vv:.0f}',ha='center',fontsize=9)
ax.set_xticks(x); ax.set_xticklabels(['Italy','Germany','Belgium']); ax.set_ylabel('Thousand tonnes'); ax.legend(frameon=False,ncol=3,loc='upper right')
ax.set_title('India green coffee into three EU markets fell in 2025',loc='left'); save(fig,'india_volume')
# 3 price premium vs Vietnam
fig,ax=plt.subplots(figsize=(7.2,3.6))
ms=['Italy','Germany','Belgium']
p25=[F['md'][f'{m}|green']['uv']/F['md'][f'{m}|green']['vnuv']-1 for m in ms]; p26=[F['ytd'][m]['prem'] for m in ms]
b1=ax.bar(x-0.19,[v*100 for v in p25],0.36,color=TEAL,label='2025 (annual)'); b2=ax.bar(x+0.19,[v*100 for v in p26],0.36,color=NAVY,label='Jan-Sep 2026')
for bb in (b1,b2):
    for b in bb: ax.text(b.get_x()+b.get_width()/2,b.get_height()+0.6,f'{b.get_height():.1f}%',ha='center',fontsize=9)
ax.set_xticks(x); ax.set_xticklabels(ms); ax.set_ylim(0,34); ax.set_ylabel('India unit value above Vietnam (%)'); ax.legend(frameon=False,loc='upper left'); ax.set_title('India earns a price premium over Vietnam in the EU',loc='left'); save(fig,'premium')
# 4 EUDR
fig,ax=plt.subplots(figsize=(7.2,3.6)); lab=['Low','Base','High']
c=F['eudr_cost']; be=F['eudr_be']
b1=ax.bar(x-0.19,c,0.36,color=BROWN,label='EUDR cost per tonne'); b2=ax.bar(x+0.19,be,0.36,color=AMB,label='Break-even premium per tonne')
for bb in (b1,b2):
    for b in bb: ax.text(b.get_x()+b.get_width()/2,b.get_height()+8,f'{b.get_height():.0f}',ha='center',fontsize=9)
ax.set_xticks(x); ax.set_xticklabels(lab); ax.set_ylabel('EUR per tonne'); ax.legend(frameon=False,loc='upper left'); ax.set_title('EUDR cost is small in Base, large in the High case',loc='left'); save(fig,'eudr')
# 5 instant vs green
fig,ax=plt.subplots(figsize=(7.2,3.6))
vals=[F['uv_green_kg'],F['inst_net'][0],F['inst_net'][1],F['inst_net'][2]]; labs=['Green','Instant\nfavourable','Instant\nbase','Instant\nadverse']
bb=ax.bar(labs,vals,color=[NAVY,TEAL,TEAL,TEAL],width=0.6)
for b,v in zip(bb,vals): ax.text(b.get_x()+b.get_width()/2,v+0.08,f'{v:.2f}',ha='center',fontsize=10)
ax.set_ylim(0,6.3); ax.set_ylabel('EUR per kg of green-bean equivalent'); ax.set_title('Instant does not beat green at EU prices',loc='left'); save(fig,'instant')
print('ok')
