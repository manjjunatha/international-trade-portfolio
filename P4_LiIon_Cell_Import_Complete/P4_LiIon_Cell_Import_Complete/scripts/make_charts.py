import json, matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt, numpy as np
V = json.load(open('/home/claude/vals.json'))
G, B, GR, GY, RD = '#1F2933', '#1F6FEB', '#2E9E5B', '#9AA5B1', '#D64545'
plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 10, 'axes.spines.top': False, 'axes.spines.right': False})
def src(ax, t): ax.text(0, -0.2, t, transform=ax.transAxes, fontsize=7.5, color='#52606D', ha='left', va='top')
ts = {r['raw']: r for r in V['ts']}; tot = V['ts_total']
SRC = 'Source: TradeStat (Ministry of Commerce), HS 85076000, report of 8 Dec 2026.'
fy = ['FY2022-23', 'FY2023-24', 'FY2024-25', 'FY2025-26']
# 1 imports by year
fig, ax = plt.subplots(figsize=(7.2, 3.9))
ch = [ts['CHINA P RP']['v'][i]/1000 for i in range(4)]; hk = [ts['HONG KONG']['v'][i]/1000 for i in range(4)]
ot = [(tot[i]-ts['CHINA P RP']['v'][i]-ts['HONG KONG']['v'][i])/1000 for i in range(4)]
ax.bar(fy, ch, color=B, label='China'); ax.bar(fy, hk, bottom=ch, color='#7FB0F5', label='Hong Kong')
ax.bar(fy, ot, bottom=[a+b for a, b in zip(ch, hk)], color=GY, label='All other countries')
for i in range(4):
    ax.text(i, tot[i]/1000+0.08, f"US${tot[i]/1000:.2f} bn\nChina {V['kpi']['china'][['fy23','fy24','fy25','fy26'][i]]*100:.0f}%", ha='center', fontsize=8, color=G)
ax.set_ylim(0, 5.6); ax.set_ylabel('US$ billion'); ax.legend(frameon=False, loc='upper left')
ax.set_title("India's imports of Li-ion accumulators (HS 85076000)", loc='left', fontweight='bold', color=G)
src(ax, SRC + ' Country of origin as recorded by TradeStat.')
fig.tight_layout(); fig.savefig('charts/c1_imports.png', dpi=200); plt.close()
# 2 shares FY26
top = sorted(V['ts'], key=lambda r: -r['v'][3])[:8]
fig, ax = plt.subplots(figsize=(7.2, 3.8))
names = [r['name'] for r in top][::-1]; vals = [r['sh'][3]*100 for r in top][::-1]
ax.barh(names, vals, color=[B if n == 'China' else GY for n in names])
for i, v in enumerate(vals): ax.text(v+0.8, i, f"{v:.1f}%", va='center', fontsize=9)
ax.set_xlim(0, 100); ax.set_xlabel('Share of FY2025-26 import value (%)')
ax.set_title(f"China {V['kpi']['china']['fy26']*100:.1f}% (with Hong Kong {V['kpi']['chinahk']['fy26']*100:.1f}%); HHI {V['kpi']['hhi']['fy26']:,.0f}", loc='left', fontweight='bold', color=G)
src(ax, SRC + ' HHI over all countries (0-10,000).')
fig.tight_layout(); fig.savefig('charts/c2_shares.png', dpi=200); plt.close()
# 3 landed index
L = V['landed']; o = [x['o'].replace(' (Poland/Hungary)', '') for x in L]
x = np.arange(len(L)); w = 0.38
fig, ax = plt.subplots(figsize=(7.2, 3.9))
b1 = ax.bar(x-w/2, [l['idxA'] for l in L], w, color=B, label='Today: 5% end-use BCD; verified FTA rates')
b2 = ax.bar(x+w/2, [l['idxC'] for l in L], w, color=GR, label='If concession lapses (10% BCD); verified FTA rates')
for r in list(b1)+list(b2): ax.text(r.get_x()+r.get_width()/2, r.get_height()+1.5, f"{r.get_height():.0f}", ha='center', fontsize=8)
ax.axhline(100, color=G, lw=0.8, ls='--'); ax.set_xticks(x); ax.set_xticklabels(o, fontsize=8.5); ax.set_ylim(0, 170)
ax.set_ylabel('Landed-cost index (China = 100)'); ax.legend(frameon=False, loc='upper left', fontsize=8)
ax.set_title('Landed cost of cells by origin, Base price premia', loc='left', fontweight='bold', color=G)
src(ax, 'Source: LiIon_Import_Model.xlsx (5_Scoring). Premia are assumptions; duties per Notif. 45/2025, 46/2011 and Japan CEPA.')
fig.tight_layout(); fig.savefig('charts/c3_landed.png', dpi=200); plt.close()
# 4 net benefit
fig, ax = plt.subplots(figsize=(7.2, 3.9))
sh = [0, 20, 30, 40]
for key, col, lab in [('A|Low', GY, 'A Low P(China)'), ('A|Base', B, 'A Base'), ('A|High', GR, 'A High'), ('B|Base', RD, 'B China shock (P=100%)'), ('C|Base', '#B8860B', 'C Concession lapses, Base')]:
    ax.plot(sh, V['grid'][key]['net'], marker='o', color=col, label=lab)
ax.axhline(0, color=G, lw=0.8); ax.set_xticks(sh); ax.set_xticklabels([f'{s}%' for s in sh])
ax.set_xlabel(f"Share of cell volume moved from China to {V['dec_alts']}"); ax.set_ylabel('Net benefit, US$ per kWh of total volume')
ax.legend(frameon=False, fontsize=8, loc='lower left')
ax.set_title('Shifting volume costs more than the disruption it avoids', loc='left', fontweight='bold', color=G)
src(ax, 'Source: LiIon_Import_Model.xlsx (6_Decision). Net = expected disruption saving - extra landed cost - qualification cost.')
fig.tight_layout(); fig.savefig('charts/c4_net.png', dpi=200); plt.close()
# 5 score
S = sorted(V['score'], key=lambda s: -s['score'])
fig, ax = plt.subplots(figsize=(7.2, 3.6))
ax.barh([s['o'].replace(' (Poland/Hungary)', '') for s in S][::-1], [s['score'] for s in S][::-1], color=[B if s['o'] == 'China' else GR for s in S][::-1])
for i, s in enumerate(S[::-1]): ax.text(s['score']+0.8, i, f"{s['score']:.1f}", va='center', fontsize=9)
ax.set_xlim(0, 95); ax.set_xlabel('Origin score (0-100)')
ax.set_title('Origin ranking (score out of 100)', loc='left', fontweight='bold', color=G)
src(ax, 'Weights: landed 35%, safety 25%, duty 20%, scale 20%. Scale = FY2025-26 value shipped to India (TradeStat).')
fig.tight_layout(); fig.savefig('charts/c5_score.png', dpi=200); plt.close()
print('charts ok')
