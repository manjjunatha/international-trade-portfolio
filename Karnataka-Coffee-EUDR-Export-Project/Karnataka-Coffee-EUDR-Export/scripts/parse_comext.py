import pandas as pd, glob, warnings, hashlib
warnings.filterwarnings('ignore')
def parse(f):
    d=pd.read_excel(f,sheet_name='Data',header=None,dtype=object)
    rows=[];ctx={};times=None;mode=False
    for i in range(len(d)):
        r=d.iloc[i].tolist(); a=r[0]
        if isinstance(a,str) and a in('PARTNER','PRODUCT','FLOW','INDICATORS'):
            ctx[a]=r[2]; mode=False; continue
        if a=='TIME':
            times=[str(x) for x in r[1:]]; continue
        if isinstance(a,str) and a.startswith('REPORTER (Labels)'):
            mode=True; continue
        if mode and isinstance(a,str) and a.strip():
            for t,v in zip(times,r[1:]):
                if t in ('nan','None'): continue
                rows.append((a,ctx.get('PARTNER'),ctx.get('PRODUCT'),ctx.get('FLOW'),ctx.get('INDICATORS'),t,v))
        elif mode and (a is None or (isinstance(a,float))):
            mode=False
    t=pd.DataFrame(rows,columns=['reporter','partner','product','flow','indicator','period','value'])
    t['value']=pd.to_numeric(t['value'],errors='coerce')
    return t
if __name__=='__main__':
    fs=sorted(glob.glob('/mnt/user-data/uploads/ds-045409__custom_24648820_spreadsheet*.xlsx'))
    T={}
    for f in fs:
        t=parse(f); T[f]=t
        print(f.split('/')[-1],t.shape,'partners',t.partner.nunique(),'products',t['product'].nunique(),'inds',t.indicator.nunique(),'periods',sorted(t.period.unique())[:4],'..')
    keys=list(T)
    base=T[keys[0]].sort_values(['reporter','partner','product','indicator','period']).reset_index(drop=True)
    for k in keys[1:]:
        o=T[k].sort_values(['reporter','partner','product','indicator','period']).reset_index(drop=True)
        print('identical to first:',base.equals(o))
    base.to_csv('/home/claude/build/comext_tidy.csv',index=False)
    print(base.head(5).to_string())
    print(base.reporter.unique(), base.partner.unique(), base['product'].unique(), base.indicator.unique(), base.flow.unique())
