import json, sys
sys.path.insert(0, '/home/claude')
from common import pretty
from openpyxl import load_workbook
wb = load_workbook('/home/claude/LiIon_Import_Model.xlsx', data_only=True)
CM = json.load(open('/home/claude/cellmap.json'))
def g(ref):
    s, c = ref.split('!'); return wb[s][c].value
V = {'orig': CM['orig']}
for k in ['cagr_total','cagr_china','uv_china','qty_mnos','qty_growth','fx_fy26','fx_q1','bt_fy26','koan_diff','q1_usd_growth','cell_china','fx']:
    V[k] = g(CM[k])
w2 = wb['2_India_Imports']; N0, NL, NT = CM['ts_N0'], CM['ts_NL'], CM['ts_NT']
rows = []
for r in range(N0, NL + 1):
    raw = w2.cell(row=r, column=1).value
    rows.append({'raw': raw, 'name': pretty(raw), 'v': [w2.cell(row=r, column=c).value for c in range(2, 8)],
                 'q': [w2.cell(row=r, column=c).value for c in range(8, 12)], 'sh': [w2.cell(row=r, column=c).value for c in range(12, 18)],
                 'uv': w2.cell(row=r, column=18).value, 'eu': w2.cell(row=r, column=20).value})
V['ts'] = rows
V['ts_total'] = [w2.cell(row=NT + 1, column=c).value for c in range(2, 8)]
V['kpi'] = {}
cols = ['fy23', 'fy24', 'fy25', 'fy26', 'ytd25', 'ytd26']
for key, r in CM['ts_kpi_rows'].items():
    V['kpi'][key] = {c: w2.cell(row=r, column=2 + i).value for i, c in enumerate(cols)}
w5, w6, w4, w3 = wb['5_Scoring'], wb['6_Decision'], wb['4_Duties'], wb['3_Origin_Prices']
LR0, SR0, RR0 = CM['LR0'], CM['SR0'], CM['RR0']
V['landed'] = [{'o': w5.cell(row=LR0+i, column=1).value, 'prem': w5.cell(row=LR0+i, column=2).value, 'cif': w5.cell(row=LR0+i, column=5).value,
   'dutyA': w5.cell(row=LR0+i, column=6).value, 'landA': w5.cell(row=LR0+i, column=7).value, 'idxA': w5.cell(row=LR0+i, column=8).value,
   'dutyC': w5.cell(row=LR0+i, column=9).value, 'landC': w5.cell(row=LR0+i, column=10).value, 'idxC': w5.cell(row=LR0+i, column=11).value, 'rs': w5.cell(row=LR0+i, column=12).value} for i in range(7)]
V['risk'] = [{'o': w5.cell(row=RR0+i, column=1).value, 'risk': w5.cell(row=RR0+i, column=6).value, 'pL': w5.cell(row=RR0+i, column=7).value, 'pB': w5.cell(row=RR0+i, column=8).value, 'pH': w5.cell(row=RR0+i, column=9).value} for i in range(7)]
V['score'] = [{'o': w5.cell(row=SR0+i, column=1).value, 'land': w5.cell(row=SR0+i, column=2).value, 'safe': w5.cell(row=SR0+i, column=3).value, 'duty': w5.cell(row=SR0+i, column=4).value, 'scale': w5.cell(row=SR0+i, column=5).value, 'score': w5.cell(row=SR0+i, column=6).value, 'rank': w5.cell(row=SR0+i, column=7).value, 'imp': w5.cell(row=SR0+i, column=9).value} for i in range(7)]
for k in ['rec','alts','maxprem','actprem','tested','revP','baseP','revM','chinaland','chinars','qualkwh','sentence','sunkprem','altprem']:
    V['dec_'+k] = g(CM['dec_'+k])
for k in ['rev_shift','rev_idx1','rev_idx2','rev_net20','rev_net40','rev_pstar','alt1','alt2']:
    V[k] = g(CM[k])
V['grid'] = {}
w6g = w6
for key, r in CM['combo_rows'].items():
    V['grid'][key] = {'Pc': w6g.cell(row=r, column=3).value, 'net': [w6g.cell(row=r, column=c).value for c in (9,10,11,12)], 'rec': w6g.cell(row=r, column=13).value}
V['checks'] = [g(c) for c in CM['checks']]
V['dutylines'] = {'mfn': g(CM['bcd_mfn']), 'c325': g(CM['bcd_325']), 'cell': g(CM['bcd_cell']), 'pack': g(CM['bcd_pack']), 'sws': g(CM['sws']), 'igst': g(CM['igst'])}
V['fta'] = [{'o': w4.cell(row=15+i, column=1).value, 'rate': w4.cell(row=15+i, column=3).value, 'effA': w4.cell(row=15+i, column=5).value, 'effC': w4.cell(row=15+i, column=6).value} for i in range(7)]
V['prem'] = [{'o': w3.cell(row=13+i, column=1).value, 'low': w3.cell(row=13+i, column=2).value, 'base': w3.cell(row=13+i, column=3).value, 'high': w3.cell(row=13+i, column=4).value, 'obs': w3.cell(row=13+i, column=8).value} for i in range(7)]
json.dump(V, open('/home/claude/vals.json', 'w'), indent=1, default=str)
print(json.dumps({k: V[k] for k in ['dec_rec','dec_alts','dec_sunkprem','dec_altprem','rev_pstar','checks']}, default=str))
print(V['kpi']['china'], V['kpi']['hhi'])
