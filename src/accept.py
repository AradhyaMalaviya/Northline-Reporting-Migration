from pathlib import Path
import win32com.client as com
x=com.DispatchEx('Excel.Application')
x.DisplayAlerts=False
try:
    def book(name):
        return x.Workbooks.Open(str(Path(name).resolve()),0,True)
    w=book('Northline.xlsx')
    for obj in w.Worksheets('Pivot').ChartObjects():
        pt=obj.Chart.PivotLayout.PivotTable
        pt.PivotFields('PeriodID').CurrentPage='24'
        print(pt.Name,pt.TableRange1.Rows(pt.TableRange1.Rows.Count).Cells(1,2).Value,flush=True)
        pt.PivotFields('PeriodID').ClearAllFilters()
    model=book('PowerPivot.xlsx')
    print('model',model.Model.ModelTables.Count,model.Model.ModelMeasures.Count,model.Model.ModelRelationships.Count,flush=True)
    sh=model.Worksheets(1)
    print(sh.Range('A8:I10').Value,sh.Range('A32:I33').Value,flush=True)
    model.Close(False)
    console=book('Close.xlsm')
    print('VBA',console.HasVBProject,flush=True)
    ctl=console.Worksheets(1)
    for status in ['PASS','HOLD']:
        x.Run("'Close.xlsm'!RunClose")
        print(ctl.Range('A4:G4').Value,flush=True)
        assert ctl.Range('B4').Value==status and ctl.Range('D4').Value==192
        ctl.Range('B31').Value=511451
finally:
    while x.Workbooks.Count:x.Workbooks(1).Close(False)
    x.Quit()
