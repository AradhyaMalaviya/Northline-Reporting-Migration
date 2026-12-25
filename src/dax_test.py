from pathlib import Path
import win32com.client as com,json
from data import save
model=json.loads(Path('bi/Northline.SemanticModel/model.bim').read_text())['model']
x=com.DispatchEx('Excel.Application')
x.DisplayAlerts=False
w=x.Workbooks.Add()
try:
    from model import folder_parameter
    w.Model.Initialize()
    w.Queries.Add('DataFolder',folder_parameter(Path('data').resolve()))
    for tab in model['tables']:
        name=tab['name']
        w.Queries.Add(name,'\n'.join(tab['partitions'][0]['source']['expression']))
        con=w.Connections.Add2('Query - '+name,'',f'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={name};Extended Properties=""',name,6,True,False)
        con.OLEDBConnection.BackgroundQuery=False
        con.Refresh()
        x.CalculateUntilAsyncQueriesDone()
        print(name,[(a.Name,a.RecordCount) for a in w.Model.ModelTables],flush=True)
    tables=w.Model.ModelTables
    for r in model['relationships']:
        w.Model.ModelRelationships.Add(tables('Sales').ModelTableColumns(r['fromColumn']),tables(r['toTable']).ModelTableColumns(r['toColumn']))
    for m in tab['measures']:
        fmt=w.Model.ModelFormatPercentageNumber if '%' in m['formatString'] else w.Model.ModelFormatWholeNumber
        w.Model.ModelMeasures.Add(m['name'],tables('Sales'),'\n'.join(m['expression']),fmt)
    print('Measures',w.Model.ModelMeasures.Count,flush=True)
    cnn=w.Model.DataModelConnection.ModelConnection.ADOConnection
    rs=cnn.Execute(Path('bi/Reconcile.dax').read_text())[0]
    rows=[[f.Name.strip('[]') for f in rs.Fields]]
    while not rs.EOF:
        rows.append([f.Value for f in rs.Fields])
        rs.MoveNext()
    print(rows[0],rows[-1])
    save('checks/Tabular.csv',rows)
    sh=w.Worksheets(1);sh.Name='Performance'
    sh.Range('A1:I2').Merge();sh.Range('A1').Value='   NORTHLINE   /   Power Pivot   /   monthly performance in INR'
    sh.Range('A1:I2').Interior.Color=0x533616;sh.Range('A1:I2').Font.Color=0xFFFFFF;sh.Range('A1:I2').Font.Size=17
    sh.Range('A3').Value='Filter region and category below. Use Data > Refresh All to update the model from the four CSV extracts.'
    cache=w.PivotCaches().Create(2,w.Model.DataModelConnection,6)
    pt=cache.CreatePivotTable(sh.Range('A8'),'Performance')
    for key,ori in [('Period].[Month',1),('Customer].[Region',3),('Product].[Category',3)]:
        pt.CubeFields('['+key+']').Orientation=ori
    for metric in rows[0][1:]:pt.CubeFields('[Measures].['+metric+']').Orientation=4
    pt.TableStyle2='PivotStyleMedium9'
    sh.Columns('A:I').ColumnWidth=15
    sh.Range('G9:I33').NumberFormat='0.00%'
    x.ActiveWindow.Zoom=85
    x.ActiveWindow.DisplayGridlines=False
    w.Queries('DataFolder').Formula=Path('bi/DataFolder.pq').read_text()
    w.SaveAs(str(Path('PowerPivot.xlsx').resolve()),51)
finally:
    w.Close(False);x.Quit()
