from pathlib import Path
from tempfile import TemporaryDirectory
import subprocess,sys,shutil,zipfile,csv
import win32com.client as com
root=Path.cwd()
with TemporaryDirectory() as td:
    temp=Path(td)
    shutil.copy('src/Reporting.bas',temp)
    import ms_ovba
    shutil.copytree(Path(ms_ovba.__file__).parent,temp/'ms_ovba',ignore=shutil.ignore_patterns('*.new','__pycache__'))
    # Avoid pre-1970 local timestamps in the Windows CRT.
    bootstrap = """from datetime import timedelta
from ms_dtyp.filetime import Filetime
Filetime.from_msfiletime = classmethod(lambda cls,n: cls(1601,1,1)+timedelta(microseconds=n//10))
from ms_ovba_compression.ms_ovba import MsOvba
def literal(self,b):
    payload=b''.join(bytes([0])+b[i:i+8] for i in range(0,len(b),8))
    assert 0<len(payload)<=4096
    return bytes([1])+(0xb000+len(payload)-1).to_bytes(2,'little')+payload
MsOvba.compress=literal
from ms_ovba.__main__ import main
main()"""
    subprocess.run([sys.executable,'-c',bootstrap,'.'],cwd=temp,check=True)
    from oletools.olevba import VBA_Parser
    modules=VBA_Parser(str(temp/'vbaProject.bin'))
    try:
        source={n:s for _,_,n,s in modules.extract_macros()}
        assert source['Reporting.bas'].splitlines()==Path('src/Reporting.bas').read_text().splitlines()
    finally:modules.close()
    x=com.DispatchEx('Excel.Application')
    x.DisplayAlerts=False
    w=x.Workbooks.Add(-4167)
    try:
        s=w.Worksheets(1);s.Name='Close'
        x.ActiveWindow.DisplayGridlines=False
        s.Columns('A:I').ColumnWidth=14;s.Columns(1).ColumnWidth=22
        s.Range('A1:I2').Merge();s.Range('A1').Value='   NORTHLINE   /   Monthly close control'
        s.Range('A1').Font.Size=18
        s.Range('A3').Value='Open Northline.xlsx in this Excel window, then use Alt+F8 > RunClose. Results append below row 33.'
        s.Range('A4:F4').Value=(('Status','Pending','Checks',0,'Issues',0),)
        s.Range('A6').Value='SQL control totals   /   24 months   /   INR     |     Rebuild this console when the approved baseline changes.'
        rows=list(csv.reader(open('checks/Monthly.csv')))
        s.Range('A8:A31').NumberFormat='@'
        s.Range('A7:I31').Value=tuple(tuple(float(v) if i and j and v else (v or None) for j,v in enumerate(row)) for i,row in enumerate(rows))
        s.Range('B8:F31').NumberFormat='#,##0';s.Range('G8:I31').NumberFormat='0.00%'
        s.Range('A33:E33').Value=(('Local run time','Status','Checks','Issues','First exception'),)
        for addr in ['A1:I2','A7:I7','A33:I33','A4:I4']:
            r=s.Range(addr);r.Interior.Color=0x533616 if addr!='A4:I4' else 0x706B09;r.Font.Bold=True;r.Font.Color=0xffffff
        for i in range(8,32,2):s.Range(f'A{i}:I{i}').Interior.Color=0xF2F4E5
        w.SaveAs(str(temp/'base.xlsm'),52)
    finally:w.Close(False);x.Quit()
    with zipfile.ZipFile(temp/'base.xlsm') as z, zipfile.ZipFile('Close.xlsm','w',zipfile.ZIP_DEFLATED) as out:
        for f in z.namelist():
            b=z.read(f)
            if f=='xl/workbook.xml':b=b.replace(b'<workbookPr ',b'<workbookPr codeName="ThisWorkbook" ')
            if f=='xl/worksheets/sheet1.xml':b=b.replace(b'<dimension ',b'<sheetPr codeName="Sheet1"/><dimension ')
            if f=='[Content_Types].xml':
                b=b.replace(b'</Types>',b'<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>')
            if f=='xl/_rels/workbook.xml.rels':
                b=b.replace(b'</Relationships>',b'<Relationship Id="rIdVBA" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
            out.writestr(f,b)
        out.write(temp/'vbaProject.bin','xl/vbaProject.bin')
