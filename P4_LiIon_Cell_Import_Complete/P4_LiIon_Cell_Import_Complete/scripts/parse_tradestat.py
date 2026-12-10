import glob, os, re, json
from openpyxl import load_workbook
D='/home/claude/new/01_TradeStat_India_Imports/'
def rows(f):
    ws=load_workbook(f,data_only=True).active
    return [r for r in ws.iter_rows(min_row=4,values_only=True) if r[1]]
def num(x): return float(x) if isinstance(x,(int,float)) else 0.0
def annual(fy_a, fy_b, f):
    out={}; tot=None
    for r in rows(f):
        if r[1]=='Total': tot=(num(r[2]),num(r[3]),num(r[5]),num(r[6])); continue
        out[r[1]]={fy_a:(num(r[2]),num(r[5])), fy_b:(num(r[3]),num(r[6]))}
    return out,tot
A={}; T={}
for fa,fb,f in [('FY2022-23','FY2023-24','2022-2023'),('FY2023-24','FY2024-25','2023-2024'),('FY2024-25','FY2025-26','2024-2025')]:
    o,t=annual(fa,fb,D+f'Value_USD_Million/TradeStat_India_Import_HS85076000_{f}_Value_USD_Million.xlsx'); A[f]=o; T[f]=t
countries=sorted(set(c for o in A.values() for c in o))
print('countries',len(countries))
# consistency of overlapping years
mx={'FY2023-24':[0,0],'FY2024-25':[0,0]}
for fy,(f1,f2) in {'FY2023-24':('2022-2023','2023-2024'),'FY2024-25':('2023-2024','2024-2025')}.items():
    for c in countries:
        a=A[f1].get(c,{}).get(fy,(0,0)); b=A[f2].get(c,{}).get(fy,(0,0))
        mx[fy][0]=max(mx[fy][0],abs(a[0]-b[0])); mx[fy][1]=max(mx[fy][1],abs(a[1]-b[1]))
print('overlap max abs diff (value $M, qty):',mx)
# final annual table, latest file wins
FY={}
for f,fys in [('2022-2023',['FY2022-23','FY2023-24']),('2023-2024',['FY2023-24','FY2024-25']),('2024-2025',['FY2024-25','FY2025-26'])]:
    for c,d in A[f].items():
        for fy in fys: FY.setdefault(c,{})[fy]=d[fy]
tot_fy={'FY2022-23':T['2022-2023'][0],'FY2023-24':T['2023-2024'][0],'FY2024-25':T['2024-2025'][0],'FY2025-26':T['2024-2025'][1]}
totq={'FY2022-23':T['2022-2023'][2],'FY2023-24':T['2023-2024'][2],'FY2024-25':T['2024-2025'][2],'FY2025-26':T['2024-2025'][3]}
for fy in tot_fy:
    sv=sum(FY[c][fy][0] for c in FY if fy in FY[c]); sq=sum(FY[c][fy][1] for c in FY if fy in FY[c])
    print(fy,'total row',tot_fy[fy],'sum countries',round(sv,2),'| qty total row',totq[fy],'sum',sq)
# monthly
mon=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
M={'value':{},'qty':{}}; MT={'value':{},'qty':{}}
for kind,sub,suf in [('value','Value_USD_Million','Value_USD_Million'),('qty','Quantity','Quantity')]:
    for m in mon:
        for yr in (2024,2025):
            f=D+f'{sub}/TradeStat_India_Import_HS85076000_{m}-{yr}_{suf}.xlsx'
            if not os.path.exists(f): continue
            ws=load_workbook(f,data_only=True).active; hdr=[c for c in list(ws.iter_rows(min_row=3,max_row=3,values_only=True))[0]]
            fl=lambda h: re.search(r'\((\w)\)',h).group(1) if h and re.search(r'\((\w)\)',h) else ''
            for r in rows(f):
                if r[1]=='Total':
                    MT[kind][(m,yr)]=num(r[2]); MT[kind][(m,yr+1)]=num(r[3]); continue
                M[kind].setdefault(r[1],{})[(m,yr)]=num(r[2]); M[kind][r[1]][(m,yr+1)]=num(r[3])
            M.setdefault('flags',{})[(m,yr)]=(fl(hdr[2]),fl(hdr[3]))
print('flags sample',{k:v for k,v in M['flags'].items() if k[0] in ('Apr','Sep','Oct','Nov','Dec') and k[1]==2025})
# months available for totals
def mt(kind,m,y): return MT[kind].get((m,y))
fy26=[('Apr',2025),('May',2025),('Jun',2025),('Jul',2025),('Aug',2025),('Sep',2025),('Oct',2025),('Nov',2025),('Dec',2025),('Jan',2026),('Feb',2026),('Mar',2026)]
have=[mt('value',m,y) for m,y in fy26]; print('FY26 monthly value totals',have)
print('sum known',sum(x for x in have if x), 'annual',tot_fy['FY2025-26'],'implied Dec',round(tot_fy['FY2025-26']-sum(x for x in have if x),2))
# YTD Apr-Sep
def ytd(kind,y): 
    out={}
    for c,d in M[kind].items(): out[c]=sum(d.get((m,y),0) for m in ['Apr','May','Jun','Jul','Aug','Sep'])
    return out
YV25,YV26,YQ25,YQ26=ytd('value',2025),ytd('value',2026),ytd('qty',2025),ytd('qty',2026)
print('Apr-Sep value 2025 total',round(sum(YV25.values()),2),'2026 total',round(sum(YV26.values()),2),'monthly-total rows:',round(sum(mt('value',m,2025) for m in ['Apr','May','Jun','Jul','Aug','Sep']),2),round(sum(mt('value',m,2026) for m in ['Apr','May','Jun','Jul','Aug','Sep']),2))
print('Apr-Sep qty 2025',sum(YQ25.values()),'2026',sum(YQ26.values()))
# cumulative cross-check: Jan-Sep2026 from Sep-2025 file total vs monthly sum
ws=load_workbook(D+'Value_USD_Million/TradeStat_India_Import_HS85076000_Sep-2025_Value_USD_Million.xlsx',data_only=True).active
tr=[r for r in ws.iter_rows(min_row=4,values_only=True) if r[1]=='Total'][0]
print('Sep file cumulative Jan-Sep 2025/2026',tr[5],tr[6],'monthly sums',round(sum(mt('value',m,2025) for m in mon[:9]),2),round(sum(mt('value',m,2026) for m in mon[:9]),2))
out={'countries':countries,'FY':FY,'tot_fy':tot_fy,'totq':totq,
 'ytd':{'v25':YV25,'v26':YV26,'q25':YQ25,'q26':YQ26},
 'monthly_total_value':{f'{m}-{y}':v for (m,y),v in MT['value'].items()},
 'monthly_total_qty':{f'{m}-{y}':v for (m,y),v in MT['qty'].items()}}
json.dump(out,open('/home/claude/tradestat.json','w'),indent=0)
