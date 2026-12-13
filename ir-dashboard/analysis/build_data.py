"""Build a tidy Ohio public-university panel from IPEDS files (revised _rv versions preferred)."""
import pandas as pd, os, sys, json
RAW = sys.argv[1]; OUT = sys.argv[2]
def load(name):
    rv = os.path.join(RAW, name.replace('.csv', '_rv.csv'))
    p = rv if os.path.exists(rv) else os.path.join(RAW, name)
    df = pd.read_csv(p, encoding='utf-8-sig', low_memory=False)
    df.columns = df.columns.str.strip()
    return df, os.path.basename(p)

hd, _ = load('HD2023.csv')
IDS = {200800:'Akron',201441:'Bowling Green',201690:'Central State',201885:'Cincinnati',
       202134:'Cleveland State',203517:'Kent State',204024:'Miami',204796:'Ohio State',
       204857:'Ohio University',205443:'Shawnee State',206084:'Toledo',206604:'Wright State',
       206695:'Youngstown State'}
inst = hd[hd.UNITID.isin(IDS)][['UNITID','INSTNM','C21BASIC','INSTSIZE','LATITUDE','LONGITUD']].copy()
inst['short'] = inst.UNITID.map(IDS)
inst['carnegie'] = inst.C21BASIC.map({15:'R1',16:'R2',18:"Master's",20:"Master's",22:"Bacc./Assoc."}).fillna('Other')

log = []
ret = []
for y in range(2018, 2025):
    df, f = load(f'ef{y}d.csv')
    d = df[df.UNITID.isin(IDS)][['UNITID','RET_PCF','RET_PCP','GRCOHRT','RRFTCTA','RET_NMF','STUFACR']].copy()
    for c in d.columns[1:]: d[c] = pd.to_numeric(d[c], errors='coerce')
    d['year'] = y; ret.append(d); log.append(f'{f}: {len(d)} of {len(IDS)} institutions')
ret = pd.concat(ret)

gr = []
for y in range(2021, 2025):
    df, f = load(f'drvgr{y}.csv')
    cols = ['UNITID','GBA4RTT','GBA5RTT','GBA6RTT','GBA6RTBK','GBA6RTHS','GBA6RTWH','GBA6RTAS','GBA6RT2M','GBA6RTM','GBA6RTW','PGBA6RT','SSBA6RT','NRBA6RT']
    d = df[df.UNITID.isin(IDS)][cols].copy()
    for c in cols[1:]: d[c] = pd.to_numeric(d[c], errors='coerce')
    d['year'] = y; gr.append(d); log.append(f'{f}: {len(d)} of {len(IDS)} institutions')
gr = pd.concat(gr)

# Data-quality checks
checks = {}
checks['retention_rows'] = len(ret); checks['grad_rows'] = len(gr)
checks['retention_missing'] = int(ret.RET_PCF.isna().sum())
checks['grad_missing'] = int(gr.GBA6RTT.isna().sum())
calc = (ret.RET_NMF / ret.RRFTCTA * 100).round()
checks['retention_recalc_mismatch_gt1pt'] = int(((calc - ret.RET_PCF).abs() > 1).sum())
checks['range_ok'] = bool(ret.RET_PCF.between(0,100).all() and gr.GBA6RTT.dropna().between(0,100).all())
checks['dup_keys'] = int(ret.duplicated(['UNITID','year']).sum() + gr.duplicated(['UNITID','year']).sum())
checks['files'] = log
os.makedirs(OUT, exist_ok=True)
inst.to_csv(f'{OUT}/institutions.csv', index=False)
ret.merge(inst[['UNITID','short','carnegie']]).to_csv(f'{OUT}/retention.csv', index=False)
gr.merge(inst[['UNITID','short','carnegie']]).to_csv(f'{OUT}/graduation.csv', index=False)
json.dump(checks, open(f'{OUT}/qa_checks.json','w'), indent=1)
print(json.dumps(checks, indent=1))
