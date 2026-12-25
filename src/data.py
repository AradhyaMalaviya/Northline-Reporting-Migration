import csv, random, sqlite3
from pathlib import Path
rng=random.Random(107)
def save(file,rows):
    with open(file,'w',newline='',encoding='utf8') as f: csv.writer(f).writerows(rows)
def sample():
    save('data/Period.csv',[['PeriodID','Month']]+[[i+1,f'{2024+i//12}-{1+i%12:02}'] for i in range(24)])
    save('data/Customer.csv',[['CustomerID','Region']]+[[f'C{i:03}',('East','North','West','South')[i%4]] for i in range(160)])
    save('data/Product.csv',[['ProductID','Category']]+[[f'P{i}',v] for i,v in enumerate(['Audio','Lighting','Storage','Seating'])])
    rows=[['OrderID','PeriodID','CustomerID','ProductID','Units','Price','Cost','Status']]
    for m in range(1,25):
        for _ in range(95+2*m+(55 if m%12 in (10,11) else 0)):
            j=rng.randrange(4)
            price=[1800,920,550,3200][j]
            rows.append([f'O{len(rows):05}',m,f' c{rng.randrange(160):03} ',f'p{j}',rng.randint(1,4),
                         price*rng.choice([80,90,100,100])//100,price*[62,55,48,74][j]//100,
                         'Cancelled' if rng.random()<.055 else ' paid '])
    save('data/Raw.csv',rows+rng.sample(rows[1:],32))
def build():
    db=sqlite3.connect(':memory:')
    db.execute('PRAGMA foreign_keys=ON')
    for name in ['Period','Customer','Product','Raw']:
        with open(f'data/{name}.csv') as f:
            h,*rows=csv.reader(f)
        types={'Period':'INTEGER PRIMARY KEY','Customer':'TEXT PRIMARY KEY','Product':'TEXT PRIMARY KEY','Raw':'TEXT'}
        db.execute(f'create table {name} ('+','.join('"'+k+'" '+(types[name] if not i else 'TEXT')+' NOT NULL' for i,k in enumerate(h))+')')
        db.executemany(f'insert into {name} values ('+','.join('?'*len(h))+')',rows)
    assert not db.execute("select OrderID from (select distinct * from Raw) group by trim(OrderID) having count(*)>1").fetchall(), 'Conflicting duplicate'
    assert not db.execute("select * from Raw where upper(trim(Status)) not in ('PAID','CANCELLED') or Price glob '*[^0-9]*' or Cost glob '*[^0-9]*' or Units glob '*[^0-9]*' or Price='' or Cost=''").fetchall()
    db.executescript(Path('sql/migrate.sql').read_text())
    assert db.execute('select count(*) from Monthly').fetchone()[0]==24
    for view,q in [('Monthly','select * from Monthly'),('Mix','select * from Mix'),('Exceptions',"select OrderID,Decision from Staged where Decision!='Accepted'"),('Sales','select * from Sales order by OrderID')]:
        cur=db.execute(q)
        save(f'checks/{view}.csv',[[x[0] for x in cur.description]]+cur.fetchall())
    print(db.execute('select Decision,count(*) from Staged group by Decision').fetchall())
    print(db.execute('select sum(Revenue),sum(Profit) from Sales').fetchone())
    print(db.execute('select * from Monthly').fetchall()[-1])
    with sqlite3.connect('checks/warehouse.sqlite') as dest: db.backup(dest)
if __name__=='__main__':
    import sys
    if '--sample' in sys.argv: sample()
    build()
