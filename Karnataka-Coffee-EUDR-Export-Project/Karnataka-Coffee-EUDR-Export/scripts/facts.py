import json
from openpyxl import load_workbook
def load():
    wb=load_workbook('/mnt/user-data/outputs/Coffee_Export_Model.xlsx',data_only=True)
    d=wb['6_Decision']; s=wb['5_Scoring']; m=wb['3_Market_Data']; ie=wb['2_India_Exports']
    F={}
    mk=['Italy','Germany','Belgium','Russia','USA','Japan']
    F['blend']={d.cell(7+i,1).value:dict(A=d.cell(7+i,4).value,B=d.cell(7+i,5).value,C=d.cell(7+i,6).value,cov=d.cell(7+i,7).value,rA=d.cell(7+i,8).value,rB=d.cell(7+i,9).value,rC=d.cell(7+i,10).value,g=d.cell(7+i,2).value,so=d.cell(7+i,3).value) for i in range(6)}
    F['top']={k:[d.cell(15+i,2+j).value for i in range(3)] for j,k in enumerate('ABC')}
    F['wsol']=d['B4'].value
    F['eudr_cost']=[s.cell(30,c).value for c in (2,3,4)]; F['eudr_be']=[s.cell(31,c).value for c in (2,3,4)]
    F['eudr_cost_pct']=[s.cell(32,c).value for c in (2,3,4)]; F['eudr_be_pct']=[s.cell(33,c).value for c in (2,3,4)]
    F['prem_w']=d['B23'].value; F['prem_min']=d['B24'].value; F['prem_min_mkt']=d['C24'].value; F['go_base']=d['B25'].value; F['go_high']=d['B26'].value
    F['uv_green_kg']=s['C37'].value; F['uv_sol_kg']=s['C38'].value; F['conv']=s['C39'].value; F['proc']=s['C40'].value
    F['inst_net']=[s.cell(41,c).value for c in (2,3,4)]; F['inst_minus']=[s.cell(43,c).value for c in (2,3,4)]; F['shift']=s['B45'].value; F['be_uv']=s['B46'].value
    rows={}
    for r in range(6,18):
        k=(m.cell(r,1).value,m.cell(r,2).value)
        rows[f'{k[0]}|{k[1]}']=dict(i23=m.cell(r,4).value,i24=m.cell(r,5).value,i25=m.cell(r,6).value,cagr=m.cell(r,7).value,ind=m.cell(r,8).value,indv=m.cell(r,9).value,uv=m.cell(r,10).value,share=m.cell(r,11).value,vnuv=m.cell(r,14).value,cmean=m.cell(r,24).value,prem=m.cell(r,25).value)
    F['md']=rows
    ytd={}
    for r in range(27,30): ytd[m.cell(r,1).value]=dict(it=m.cell(r,4).value,iuv=m.cell(r,6).value,vuv=m.cell(r,9).value,prem=m.cell(r,10).value)
    F['ytd']=ytd
    F['ts']={ie.cell(5,2+j).value.split(' ')[0]:ie.cell(16,2+j).value for j in range(3)}
    F['checks']=[m.cell(r,7).value for r in (20,21,22)]
    return F
if __name__=='__main__':
    F=load(); print(json.dumps(F,indent=0,default=lambda x:round(x,4) if isinstance(x,float) else str(x))[:6000])
