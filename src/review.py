from pathlib import Path
import csv,win32com.client as com
from shutil import copyfile
target=Path('Review.xlsx').resolve()
if target.exists():raise SystemExit('Archive the existing review before creating a new review cycle.')
x=com.DispatchEx('Excel.Application');x.DisplayAlerts=False
w=x.Workbooks.Open(str(Path('src/template.xlsx').resolve()))
try:
    while w.Worksheets.Count>2:w.Worksheets(w.Worksheets.Count).Delete()
    s=w.Worksheets(1);s.Name='Acceptance'
    g=w.Worksheets(2);g.Name='Controls'
    def band(sh,ref):
        r=sh.Range(ref);r.Font.Bold=True;r.Font.Color=0xffffff;r.Interior.Color=0x706B09;r.RowHeight=26
    for sh in [s,g]:
        sh.Activate();x.ActiveWindow.DisplayGridlines=False;x.ActiveWindow.Zoom=80
    s.Range('A1:L2').UnMerge();s.Range('A1:I2').Merge()
    s.Range('A1').Value='  NORTHLINE    /    Release review     |     Simulated stakeholder case'
    s.Range('A4').Value='Decision';s.Range('B4:C4').Merge()
    s.Range('B4').Formula='=IF(AND(COUNTIF(I8:I14,"Ready")=7,COUNTIF(Controls!E5:E14,"PASS")=10),"Review complete","HOLD")'
    band(s,'A4:C4')
    s.Range('D4').Value='Blue cells are reviewer inputs. Record a test reference and the reviewer before acceptance.'
    s.Range('A7:I7').Value=(('ID','Owner','Business need','Test / expected outcome','Evidence to inspect','Decision','Reviewer','Evidence / feedback','Gate'),)
    band(s,'A7:I7')
    items=[
    ('01','Finance','Trust monthly sales','December revenue INR 511,450 and gross profit INR 143,910.','Overview / Dec 2025'),
    ('02','Operations','Exclude invalid sales','Trace 3,132 inputs to 2,934 paid, 166 cancelled and 32 duplicate copies.','Exceptions.csv'),
    ('03','CRM lead','Use a stable retention base','December retained 69 of 109 November customers. January 2024 has no rate.','Activity + Monthly'),
    ('04','Sales lead','Explore the regional mix','Reset Pivot filters. North revenue totals INR 2,927,193. Change to period 24 and check the chart.','Pivot / Mix0'),
    ('05','Data steward','Control customer data','Confirm customer fields contain only IDs and regions. Inspect every governance exception.','Controls + Lineage.csv'),
    ('06','BI owner','Migrate without drift','Refresh Desktop and compare 192 cells. Attach the Desktop export and comparison.','DesktopComparison.csv pending'),
    ('07','Sponsor','Authorize transition','Review one parallel close, confirm the fallback owner and record formal release approval.','Signed close record pending')]
    s.Range('A8:A14').NumberFormat='@';s.Range('A8:E14').Value=tuple(items)
    for i,width in enumerate([9,17,24,39,24,17,16,26,14],1):s.Columns(i).ColumnWidth=width
    s.Range('A8:I14').WrapText=True;s.Rows('8:14').RowHeight=72
    s.Range('F8:H14').Font.Color=0xBC5600;s.Range('F8:H14').Interior.Color=0xFAF2E4
    s.Range('F8:F14').Validation.Add(3,1,1,'Pending,Accepted,Rework')
    s.Range('F8:F14').Value='Pending'
    s.Range('I8').Formula='=IF(AND(F8="Accepted",LEN(TRIM(G8))>0,LEN(TRIM(H8))>0),"Ready","Open")'
    s.Range('I8:I14').FillDown()
    s.Range('A16').Value='A completed checklist records review only. Keep the signed approval separately. No stakeholder approvals are prefilled.'
    g.Range('A1:E2').Merge();g.Range('A1').Value='  Technical controls   /   snapshot at review creation';band(g,'A1:E2')
    with open('checks/Governance.csv') as f:g.Range('A4:E14').Value=tuple(map(tuple,csv.reader(f)))
    band(g,'A4:E4');g.Columns('A:E').ColumnWidth=32;g.Columns(1).ColumnWidth=40
    s.Activate();x.CalculateFull()
    assert s.Range('B4').Value=='HOLD'
    s.Range('F8:F14').Value='Accepted';s.Range('G8:H14').Value='Test only';x.Calculate()
    assert s.Range('B4').Value=='Review complete'
    s.Range('G8:H14').ClearContents();s.Range('F8:F14').Value='Pending';x.Calculate()
    assert s.Range('B4').Value=='HOLD'
    w.SaveAs(str(target),51)
finally:w.Close(False);x.Quit()
