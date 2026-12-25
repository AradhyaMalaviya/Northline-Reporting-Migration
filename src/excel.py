import win32com.client as com, csv
from pathlib import Path
from data import save
def read(path):
    with open(path) as f:return list(csv.reader(f))
def color(h):return int.from_bytes(bytes.fromhex(h),'little')
def style(r,bg='163653',fg='FFFFFF',size=11):
    r.Interior.Color=color(bg);r.Font.Color=color(fg);r.Font.Bold=True;r.Font.Size=size
def label(s,address,text,bg='163653',fg='FFFFFF',size=11):
    r=s.Range(address);r.Merge();r.Cells(1,1).Value=text;style(r,bg,fg,size)
    r.VerticalAlignment=-4108;r.HorizontalAlignment=-4108
def lookup(key,keys,vals):
    return f'=IFERROR(_xlfn.XLOOKUP({key},{keys},{vals}),INDEX({vals},MATCH({key},{keys},0)))'
x=com.DispatchEx('Excel.Application')
x.Visible=False;x.DisplayAlerts=False;x.ScreenUpdating=False
w=x.Workbooks.Open(str(Path('src/template.xlsx').resolve()))
try:
    d,m,p,a,s,c,g,t=[w.Worksheets(i) for i in range(1,9)]
    for sheet in [d,m,p,a,s,c,g,t]:
        sheet.Activate();x.ActiveWindow.DisplayGridlines=False
        if sheet.Name!='Overview':
            x.ActiveWindow.SplitRow=1;x.ActiveWindow.FreezePanes=True
    for sh in [s,c,g,t]:
        rows=read(('checks/' if sh.Name=='Sales' else 'data/')+sh.Name+'.csv')
        if sh.Name=='Period':sh.Columns(2).NumberFormat='@'
        r=sh.Range('A1',sh.Cells(len(rows),len(rows[0])))
        r.Value=tuple(tuple(int(v) if v.isdigit() else v for v in row) for row in rows)
        sh.Columns('A:I').ColumnWidth=16
        style(r.Rows(1));r.AutoFilter()
    n=s.UsedRange.Rows.Count
    assert c.UsedRange.Rows.Count==161 and t.UsedRange.Rows.Count==25 and g.UsedRange.Rows.Count==5
    s.Range('H1:I1').Value=(('Region','Category'),)
    style(s.Range('H1:I1'))
    for col,key,dim,end in [('H','C','Customer',161),('I','D','Product',5)]:
        s.Range(col+'2').Formula=lookup(key+'2',f'{dim}!$A$2:$A${end}',f'{dim}!$B$2:$B${end}')
        s.Range(f'{col}2:{col}{n}').FillDown()
    s.Range('F2:G'+str(n)).NumberFormat='#,##0'
    a.Range('A1').Value='Customer'
    a.Range('A2:A161').Value=c.Range('A2:A161').Value
    a.Range('B1:Y1').Value=(tuple(range(1,25)),)
    style(a.Range('A1:Y1'));a.Columns(1).ColumnWidth=16
    a.Range('B2').Formula=f'=--(COUNTIFS(Sales!$C$2:$C${n},$A2,Sales!$B$2:$B${n},B$1)>0)'
    a.Range('B2:Y2').FillRight();a.Range('B2:Y161').FillDown()
    h=read('checks/Monthly.csv')[0]
    m.Range('A1:I1').Value=(tuple(h),);style(m.Range('A1:I1'))
    m.Columns('A:I').ColumnWidth=15;m.Range('A2:A25').NumberFormat='@'
    m.Range('A2:A25').Value=t.Range('B2:B25').Value
    for j in range(2,26):
        cur=chr(64+j);prev=chr(63+j)
        fs=[f'=SUMIFS(Sales!${col}$2:${col}${n},Sales!$B$2:$B${n},Period!A{j})' for col in 'FG']
        fs.extend([f'=COUNTIF(Sales!$B$2:$B${n},Period!A{j})',f'=SUM(Activity!{cur}2:{cur}161)',
                   f'=SUMPRODUCT(Activity!{prev}2:{prev}161,Activity!{cur}2:{cur}161)' if j>2 else '=0',
                   f'=C{j}/B{j}',f'=B{j}/B{j-1}-1' if j>2 else '',f'=F{j}/E{j-1}' if j>2 else ''])
        m.Range(f'B{j}:I{j}').Formula=(tuple(fs),)
        if j%2==0:m.Range(f'A{j}:I{j}').Interior.Color=color('E5F4F2')
    m.Range('B2:F25').NumberFormat='#,##0';m.Range('G2:I25').NumberFormat='0.0%;[Red](0.0%);0.0%'
    x.CalculateFull()
    print('lookup',s.Range('H2').Text,s.Range('H2').Formula,flush=True)
    assert s.Range('H2').Text in ('North','West','South','East')
    cache=w.PivotCaches().Create(1,f"'Sales'!R1C1:R{n}C9")
    for k,(row,field,metric) in enumerate([(4,'Region','Revenue'),(17,'Category','Profit')]):
        pivot=cache.CreatePivotTable(p.Range(f'A{row}'),f'Mix{k}')
        pivot.PivotFields(field).Orientation=1
        pivot.PivotFields('PeriodID').Orientation=3
        pivot.AddDataField(pivot.PivotFields(metric),metric+' INR',-4157).NumberFormat='#,##0'
        pivot.TableStyle2='PivotStyleMedium9'
        p.Activate()
        pivot.TableRange1.Select()
        chart=p.Shapes.AddChart2(201,51,355,10+235*k,470,223).Chart
        chart.SetSourceData(pivot.TableRange1)
        chart.HasTitle=True;chart.ChartTitle.Text=metric+' by '+field.lower()+'  /  INR'
        chart.HasLegend=False
        assert chart.PivotLayout.PivotTable.Name==pivot.Name
        print('PivotChart',pivot.Name,flush=True)
    p.Columns('A:D').ColumnWidth=15
    p.Range('A28').Value='Use the PeriodID filter above each table to change the paired PivotChart.'
    d.Columns('A:L').ColumnWidth=12;d.Rows('1:34').RowHeight=19
    d.Range('A3:L34').Interior.Color=color('F0F5F8')
    label(d,'A4:B4','REPORT MONTH')
    label(d,'C4:D4','2025-12','DBF3EF','005A91',14)
    d.Range('C4').NumberFormat='@';d.Range('C4').Value='2025-12'
    w.Names.Add('Months','=Monthly!$A$2:$A$25')
    d.Range('C4').Validation.Add(3,1,1,'=Months')
    label(d,'E4:L4','Choose a month at left to update the metrics and trailing six months.','F0F5F8','35506C')
    for l,r,title,col,fmt in [('A','C','REVENUE   /   INR','B','#,##0'),('D','F','GROSS PROFIT   /   INR','C','#,##0'),('G','I','MONTHLY GROWTH','H','0.0%'),('J','L','BUYER RETENTION','I','0.0%')]:
        label(d,l+'6:'+r+'6',title,'096B70')
        label(d,l+'7:'+r+'8','','FFFFFF','163653',19)
        cell=d.Range(l+'7')
        cell.Formula=lookup('$C$4','Monthly!$A$2:$A$25',f'Monthly!${col}$2:${col}$25')
        if col in 'HI':cell.Formula='=IF(C4=Monthly!A2,"N/A",'+cell.Formula[1:]+')'
        cell.NumberFormat=fmt
    d.Range('A26:F26').Value=(('Month','Revenue','Profit','Buyers','Retained','Margin'),)
    style(d.Range('A26:F26'))
    for j in range(27,33):
        for k,col in enumerate('ABCEFG',1):
            pos=f'MATCH($C$4,Months,0)-{32-j}'
            d.Cells(j,k).Formula=f'=IF({pos}<1,"",INDEX(Monthly!${col}$2:${col}$25,{pos}))'
    d.Range('B27:E32').NumberFormat='#,##0';d.Range('F27:F32').NumberFormat='0.0%'
    label(d,'G26:L26','HOW TO READ THE REPORT')
    for j,txt in enumerate(['Retention uses buyers from the prior month as its base.','Growth compares revenue with the previous month.','January 2024 has no comparison period.','Pivot  /  Filter by period ID, from 1 to 24.','Monthly  /  Compare every month with the SQL extract.','Source  /  Synthetic paid retail orders, excluding cancellations.'],27):
        label(d,f'G{j}:L{j}',txt,'FFFFFF','35506C',10)
    d.Activate()
    for anchor,title,cols,kind in [('A10:F24','Sales and gross profit  /  INR','BC',51),('G10:L24','Active and returning buyers','DE',65)]:
        r=d.Range(anchor);ch=d.ChartObjects().Add(r.Left+4,r.Top,r.Width-8,r.Height).Chart
        ch.ChartType=kind
        while ch.SeriesCollection().Count:ch.SeriesCollection(1).Delete()
        for col,clr in zip(cols,['1D507B','0CA08C']):
            ser=ch.SeriesCollection().NewSeries()
            ser.Name=d.Range(col+'26').Text;ser.XValues=d.Range('A27:A32');ser.Values=d.Range(col+'27:'+col+'32')
            if kind==51:ser.Format.Fill.ForeColor.RGB=color(clr)
            else:ser.Format.Line.ForeColor.RGB=color(clr)
        ch.HasTitle=True;ch.ChartTitle.Text=title;ch.ChartTitle.Font.Size=13;ch.HasLegend=True;ch.Legend.Position=-4107
    x.ActiveWindow.Zoom=85
    x.CalculateFull()
    print(d.Range('A7').Text,d.Range('J7').Text)
    assert d.Range('A7').Value==m.Range('B25').Value
    d.Range('C4').Value='2024-01';x.Calculate()
    assert d.Range('B32').Value==m.Range('B2').Value and d.Range('J7').Text=='N/A'
    d.Range('C4').Value='2025-12';x.CalculateFull()
    save('checks/Excel.csv',m.Range('A1:I25').Value)
    for dim in ['Period','Customer','Product','Sales']:
        w.Queries.Add('Source_'+dim,Path('bi/'+dim+'.pq').read_text())
    w.SaveAs(str(Path('Northline.xlsx').resolve()),51)
finally:
    w.Close(False);x.Quit()

