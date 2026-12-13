import pandas as pd, json, numpy as np, sys
D=sys.argv[1]
r=pd.read_csv(f'{D}/retention.csv'); g=pd.read_csv(f'{D}/graduation.csv'); i=pd.read_csv(f'{D}/institutions.csv')
names=dict(zip(i.short,i.INSTNM))
out={'names':names,'carnegie':dict(zip(i.short,i.carnegie))}
# retention by entering fall (EF year - 1)
out['retention']={s:{int(y)-1:float(v) for y,v in zip(d.year,d.RET_PCF)} for s,d in r.groupby('short')}
st=r.groupby('year').apply(lambda d: round(100*d.RET_NMF.sum()/d.RRFTCTA.sum(),1))
out['retention_state']={int(y)-1:float(v) for y,v in st.items()}
out['cohort']={s:{int(y):int(v) for y,v in zip(d.year,d.GRCOHRT)} for s,d in r.groupby('short')}
out['cohort_state']={int(y):int(v) for y,v in r.groupby('year').GRCOHRT.sum().items()}
cols={'GBA4RTT':'g4','GBA5RTT':'g5','GBA6RTT':'g6','PGBA6RT':'pell','SSBA6RT':'ssl','NRBA6RT':'neither',
      'GBA6RTWH':'white','GBA6RTBK':'black','GBA6RTHS':'hisp','GBA6RTAS':'asian','GBA6RT2M':'two','GBA6RTM':'men','GBA6RTW':'women'}
out['grad']={s:{int(y)-6:{v:(None if pd.isna(row[k]) else float(row[k])) for k,v in cols.items()} for y,row in d.set_index('year').iterrows()} for s,d in g.groupby('short')}
m=r[r.year==2019].set_index('short').RET_PCF.to_frame().join(g[g.year==2024].set_index('short').GBA6RTT)
b=np.polyfit(m.RET_PCF,m.GBA6RTT,1); rr=np.corrcoef(m.RET_PCF,m.GBA6RTT)[0,1]
out['fit']={'slope':round(b[0],3),'intercept':round(b[1],3),'r':round(rr,3),'r2':round(rr**2,3)}
out['geo']={s:[round(lo,4),round(la,4)] for s,la,lo in zip(i.short,i.LATITUDE,i.LONGITUD)}
out['qa']=json.load(open(f'{D}/qa_checks.json'))
json.dump(out,open(f'{D}/dashboard_data.json','w'))
print(out['fit'], out['retention_state'], out['cohort_state'])
