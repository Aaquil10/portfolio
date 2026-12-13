import sqlite3, pandas as pd, sys
DATA=sys.argv[1]; con=sqlite3.connect(':memory:')
for t in ['institutions','retention','graduation']:
    pd.read_csv(f'{DATA}/{t}.csv').to_sql(t,con,index=False)
sql=open(sys.argv[2]).read()
for i,q in enumerate([s for s in sql.split(';') if 'SELECT' in s],1):
    print(f'--- Q{i}'); print(pd.read_sql(q,con).to_string(index=False))
