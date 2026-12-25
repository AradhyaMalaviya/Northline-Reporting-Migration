"""Reviewable snapshot controls. Run from the project root."""
from pathlib import Path
import hashlib,csv,sqlite3,sys
from data import save
def rows(f):
    with open(f,encoding='utf-8-sig') as file:return list(csv.DictReader(file))
files=sorted(list(Path('data').glob('*.csv'))+list(Path('bi').glob('*.pq'))+[Path(f) for f in ['sql/migrate.sql','bi/Northline.SemanticModel/model.bim','bi/Reconcile.dax','checks/Excel.csv','checks/Monthly.csv','checks/Tabular.csv','src/Reporting.bas']])
manifest=[['Asset','SHA256']]+[[p.as_posix(),hashlib.sha256(p.read_bytes()).hexdigest()] for p in files]
path='checks/Lineage.csv'
if '--baseline' in sys.argv:
    with open(path,'x',newline='') as file:csv.writer(file).writerows(manifest)
with open(path) as f:approved=list(csv.reader(f))
tests=[['Control','Owner','Observed','Expected','Result']]
def check(name,owner,actual,target):
    tests.append([name,owner,actual,target,'PASS' if actual==target else 'HOLD'])
check('Snapshot change count','Data steward',len(set(map(tuple,manifest))^set(map(tuple,approved))),0)
with sqlite3.connect('file:checks/warehouse.sqlite?mode=ro',uri=True) as db:
    def scalar(q):return db.execute(q).fetchone()[0]
    check('Orphan dimension keys','Data steward',len(db.execute('pragma foreign_key_check').fetchall()),0)
    check('Unique order IDs','Operations',scalar('select count(*)-count(distinct OrderID) from Sales'),0)
    check('Invalid order values','Finance',scalar("select count(*) from Sales where trim(OrderID)='' or Units<=0 or Revenue<=0 or Profit>Revenue"),0)
    check('Unaccounted raw rows','Operations',len(rows('data/Raw.csv'))-len(rows('checks/Exceptions.csv'))-scalar('select count(*) from Sales'),0)
    check('Unrecognized statuses','Operations',scalar("select count(*) from Raw where upper(trim(Status)) not in ('PAID','CANCELLED')"),0)
    check('Complete reporting months','Finance',scalar('select count(distinct PeriodID) from Sales'),24)
    check('Unexplained revenue difference','Finance',scalar('select sum(Revenue) from Sales')-sum(int(r['Revenue']) for r in rows('checks/Monthly.csv')),0)
check('Customer data column whitelist','Data steward',list(rows('data/Customer.csv')[0]),['CustomerID','Region'])
kpis=rows('checks/Reconciliation.csv')
check('Distinct passing KPI cells','BI analyst',len({(r['Month'],r['Metric']) for r in kpis if r['Result']=='PASS'}),192)
save('checks/Governance.csv',tests)
fail=[r[0] for r in tests[1:] if r[-1]!='PASS']
print('Technical controls:',len(tests)-1,'failures:',fail)
if fail:raise SystemExit(1)
