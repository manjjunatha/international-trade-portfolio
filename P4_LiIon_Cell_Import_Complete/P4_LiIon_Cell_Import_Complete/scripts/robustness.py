import shutil, subprocess, json, itertools
from openpyxl import load_workbook
CM=json.load(open('/home/claude/cellmap.json'))
combos=list(CM['combo_rows'].keys())
res=[]
for pc,fta in itertools.product(['Low','Base','High','Observed'],[1,0]):
    shutil.copy('/home/claude/LiIon_Import_Model.xlsx','/tmp/r.xlsx')
    wb=load_workbook('/tmp/r.xlsx'); w=wb['5_Scoring']; w['B7']=pc; w['B6']=fta; wb.save('/tmp/r.xlsx')
    out=subprocess.run(['python3','/mnt/skills/public/xlsx/scripts/recalc.py','/tmp/r.xlsx','120'],capture_output=True,text=True).stdout
    assert '"total_errors": 0' in out
    wb=load_workbook('/tmp/r.xlsx',data_only=True); w6=wb['6_Decision']
    recs={k:w6.cell(row=r,column=13).value for k,r in CM['combo_rows'].items()}
    n20=max(w6.cell(row=r,column=10).value for r in CM['combo_rows'].values()); n40=max(w6.cell(row=r,column=12).value for r in CM['combo_rows'].values())
    res.append({'price_case':pc,'fta':fta,'alts':w6['B4'].value+' + '+w6['B5'].value,'headline':min(recs['A|Base'],recs['B|Base']),'recs':recs,'best_net20':n20,'best_net40':n40})
json.dump(res,open('/home/claude/robust.json','w'),indent=1)
# write static table into the workbook as tab 7
from openpyxl.styles import Font, PatternFill, Alignment
wb=load_workbook('/home/claude/LiIon_Import_Model.xlsx')
ws=wb.create_sheet('7_Robustness')
ws['A1']='7_Robustness - decision re-run under every price case, with FTA rates on and off'; ws['A1'].font=Font(name='Arial',size=14,bold=True,color='1F2933')
ws['A2']='Values are pasted from model runs by scripts/robustness.py (each run sets 5_Scoring B7 and B6, recalculates, reads 6_Decision). Re-run the script after changing any input. Largest shift with net >= 0 shown per scenario and probability case.'; ws['A2'].font=Font(name='Arial',size=9,italic=True,color='52606D')
hd=['Price case','FTA rates on?','Alternatives (top 2 by score)','Headline shift (A Base and B Base)']+[f'{k}' for k in combos]+['Best net at 20% (US$/kWh)','Best net at 40% (US$/kWh)']
for j,h in enumerate(hd):
    c=ws.cell(row=4,column=1+j,value=h); c.font=Font(name='Arial',size=10,bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F2933'); c.alignment=Alignment(wrap_text=True,vertical='center',horizontal='center')
for i,r in enumerate(res):
    row=[r['price_case'],'yes' if r['fta'] else 'no',r['alts'],r['headline']]+[r['recs'][k] for k in combos]+[round(r['best_net20'],3),round(r['best_net40'],3)]
    for j,v in enumerate(row):
        c=ws.cell(row=5+i,column=1+j,value=v); c.font=Font(name='Arial',size=10,color='0000FF')
        if isinstance(v,float) and j in range(3,13): c.number_format='0%'
ws.column_dimensions['A'].width=14; ws.column_dimensions['B'].width=12; ws.column_dimensions['C'].width=30; ws.column_dimensions['D'].width=18
ws.row_dimensions[4].height=60
for j in range(5,len(hd)+1): ws.column_dimensions[ws.cell(row=4,column=j).column_letter].width=12
ws.sheet_view.showGridLines=False
wb.save('/home/claude/LiIon_Import_Model.xlsx')
print(json.dumps([(r['price_case'],r['fta'],r['alts'],r['headline'],[k for k,v in r['recs'].items() if v>0]) for r in res]))
