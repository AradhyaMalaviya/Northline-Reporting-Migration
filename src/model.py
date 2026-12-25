import json, csv
from pathlib import Path
root=Path('data')
def folder_parameter(path):
    value=str(path).rstrip('/\\').replace('"','""')
    return f'"{value}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'
types={'PeriodID':'int64','Units':'int64','Revenue':'int64','Profit':'int64','Price':'int64','Cost':'int64'}
measures={
'Revenue':'SUM(Sales[RevenueAmount])',
'Profit':'SUM(Sales[ProfitAmount])',
'Orders':'COUNTROWS(Sales)',
'Buyers':'DISTINCTCOUNT(Sales[CustomerID])',
'Margin':'DIVIDE([Profit], [Revenue])',
'Prior Revenue':"""VAR m = MAX('Period'[PeriodID])
RETURN IF(HASONEVALUE('Period'[PeriodID]), CALCULATE([Revenue], FILTER(ALL('Period'), 'Period'[PeriodID] = m - 1)))""",
'Prior Buyers':"""VAR m = MAX('Period'[PeriodID])
RETURN IF(HASONEVALUE('Period'[PeriodID]), CALCULATE([Buyers], FILTER(ALL('Period'), 'Period'[PeriodID] = m - 1)))""",
'Retained':"""VAR m = MAX('Period'[PeriodID])
VAR previousSet = CALCULATETABLE(VALUES(Sales[CustomerID]), FILTER(ALL('Period'), 'Period'[PeriodID] = m - 1))
RETURN IF(HASONEVALUE('Period'[PeriodID]), 0 + COUNTROWS(INTERSECT(VALUES(Sales[CustomerID]), previousSet)))""",
'Growth':'DIVIDE([Revenue] - [Prior Revenue], [Prior Revenue])',
'Retention':'DIVIDE([Retained], [Prior Buyers])'}
def query(name):
    file=('Raw' if name=='Sales' else name)+'.csv'
    with (root/file).open() as f: cols=next(csv.reader(f))
    casting=', '.join('{"'+k+'", '+('Int64.Type' if k in types else 'type text')+'}' for k in cols)
    expr=f"""let
    Source = Csv.Document(File.Contents(Text.TrimEnd(DataFolder, {{"\\", "/"}}) & "\\{file}"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Headers, {{{casting}}}, "en-US")"""
    if name!='Sales':return expr+'\nin Typed',cols
    return expr+""",
    Clean = Table.TransformColumns(Typed, {{"OrderID", Text.Trim, type text}, {"Status", each Text.Upper(Text.Trim(_)), type text}, {"ProductID", each Text.Upper(Text.Trim(_)), type text}, {"CustomerID", each Text.Upper(Text.Trim(_)), type text}}),
    UniqueRows = Table.Distinct(Clean),
    Checked = if Table.IsDistinct(UniqueRows, {"OrderID"}) then UniqueRows else error "Conflicting order IDs",
    Paid = Table.SelectRows(Checked, each [Status] = "PAID"),
    Net = Table.AddColumn(Paid, "RevenueAmount", each [Units]*[Price], Int64.Type),
    Gross = Table.AddColumn(Net, "ProfitAmount", each [Units]*([Price]-[Cost]), Int64.Type),
    Output = Table.RemoveColumns(Gross, {"Price","Cost","Status"})
in Output""".replace('Table.IsDistinct(UniqueRows, {"OrderID"})','Table.RowCount(UniqueRows) = Table.RowCount(Table.Distinct(UniqueRows, {"OrderID"}))'),cols[:5]+['RevenueAmount','ProfitAmount']
def export(folder=r'C:\Northline\data'):
    parameter=folder_parameter(folder)
    Path('bi/DataFolder.pq').write_text(parameter)
    tables=[];rels=[]
    folder=Path('bi/Northline.SemanticModel')
    folder.mkdir(exist_ok=True)
    for name in ['Period','Product','Customer','Sales']:
        expr,cols=query(name)
        Path('bi/'+name+'.pq').write_text(expr)
        columns=[dict(name=k,dataType=types.get(k.replace('Amount',''),'string'),sourceColumn=k,summarizeBy='none',isHidden=k.endswith('ID') or k.endswith('Amount')) for k in cols]
        tab=dict(name=name,columns=columns,partitions=[dict(name=name,mode='import',source=dict(type='m',expression=expr.splitlines()))])
        if name=='Sales':
            tab['measures']=[dict(name=k,expression=v.splitlines(),formatString='0.00%;(0.00%);0.00%' if k in ['Margin','Retention','Growth'] else '#,0') for k,v in measures.items()]
        else:rels.append(dict(name='Sales_'+name,fromTable='Sales',fromColumn=cols[0],toTable=name,toColumn=cols[0],crossFilteringBehavior='oneDirection'))
        tables.append(tab)
    model=dict(name='Northline',compatibilityLevel=1567,model=dict(culture='en-US',defaultPowerBIDataSourceVersion='powerBI_V3',expressions=[dict(name='DataFolder',kind='m',expression=parameter)],tables=tables,relationships=rels))
    (folder/'model.bim').write_text(json.dumps(model,indent=2))
    metrics=['Revenue','Profit','Orders','Buyers','Retained','Margin','Growth','Retention']
    dax="""EVALUATE
SELECTCOLUMNS(
    ADDCOLUMNS(VALUES('Period'[Month]),
        """+',\n        '.join(f'"_{k}", [{k}]' for k in metrics)+"""),
    "Month", 'Period'[Month], """+', '.join(f'"{k}", [_{k}]' for k in metrics)+""")
ORDER BY [Month]"""
    Path('bi/Reconcile.dax').write_text(dax)
if __name__=='__main__':
    import argparse
    parser=argparse.ArgumentParser()
    parser.add_argument('--local',action='store_true',help='Point Desktop to this checkout instead of the portable default')
    export(root.resolve() if parser.parse_args().local else r'C:\Northline\data')
