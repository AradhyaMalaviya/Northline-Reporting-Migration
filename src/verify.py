import csv,sys,zipfile,re,json
from decimal import Decimal
from pathlib import Path
from data import save
def read(file):
    text=Path(file).read_text(encoding='utf-8-sig')
    rows=csv.reader(text.splitlines(),delimiter='\t' if '\t' in text.splitlines()[0] else ',')
    fields=[k.split('[')[-1].rstrip(']') for k in next(rows)]
    assert fields==['Month','Revenue','Profit','Orders','Buyers','Retained','Margin','Growth','Retention'],fields
    result={}
    for row in rows:
        assert len(row)==9 and row[0] not in result, row
        result[row[0]]=dict(zip(fields[1:],row[1:]))
    assert set(result)=={f'{y}-{m:02}' for y in (2024,2025) for m in range(1,13)}
    return result
def matches(a,b,tol):
    if not a or not b:return a==b
    return abs(Decimal(a)-Decimal(b))<=tol
def verify():
    sources={'SQL':'checks/Monthly.csv','Excel':'checks/Excel.csv','Tabular':'checks/Tabular.csv'}
    if len(sys.argv)>1:sources['Desktop']=sys.argv[1]
    data={k:read(f) for k,f in sources.items()}
    rows=[['Month','Metric',*sources,'Tolerance','Result']]
    for month,metrics in sorted(data['SQL'].items()):
        for key in metrics:
            tol=Decimal('1e-9') if key in ('Margin','Growth','Retention') else Decimal(0)
            vals=[v[month][key] for v in data.values()]
            ok=all(matches(vals[0],a,tol) for a in vals) and all(matches(vals[1],a,tol) for a in vals)
            rows.append([month,key,*vals,str(tol),'PASS' if ok else 'FAIL'])
    save('checks/'+('DesktopComparison' if 'Desktop' in sources else 'Reconciliation')+'.csv',rows)
    failures=[r for r in rows[1:] if r[-1]=='FAIL']
    print(len(rows)-1,'comparisons',len(failures),'failed',list(sources))
    assert not failures,failures[:3]
    z=zipfile.ZipFile('Northline.xlsx')
    assert not z.testzip()
    for part in ['xl/pivotTables/pivotTable','xl/charts/chart']:
        assert len([f for f in z.namelist() if f.startswith(part) and f.endswith('.xml')])==(4 if 'charts' in part else 2)
    for name in z.namelist():
        if name.startswith('xl/worksheets/sheet'):
            assert b't="e"' not in z.read(name),name
    model=json.loads(Path('bi/Northline.SemanticModel/model.bim').read_text())['model']
    fields={(t['name'],k['name']) for t in model['tables'] for k in t['columns']+t.get('measures',[])}
    files=list(Path('bi/Northline.Report').rglob('visual.json'))
    assert len(files)==14
    for f in files:
        for role in json.loads(f.read_text())['visual']['query']['queryState'].values():
            for proj in role['projections']:
                assert tuple(proj['queryRef'].split('.')) in fields
    print('Workbook and visual bindings passed')
if __name__=='__main__':verify()
