"""Export the actual sheets with desktop Excel. Requires pywin32 and pymupdf."""
from pathlib import Path
from tempfile import TemporaryDirectory
import fitz
import win32com.client as com

out=Path('docs/images')
out.mkdir(parents=True,exist_ok=True)
x=com.DispatchEx('Excel.Application')
x.DisplayAlerts=False
try:
    for book,name,area,target in [('Northline','Overview','A1:L33','excel'),('PowerPivot','Performance','A1:I33','power-pivot')]:
        w=x.Workbooks.Open(str(Path(book+'.xlsx').resolve()),0,True)
        sh=w.Worksheets(name)
        cfg=sh.PageSetup
        cfg.PrintArea=area
        cfg.Orientation=2
        cfg.Zoom=False
        cfg.FitToPagesWide=1
        cfg.FitToPagesTall=1
        cfg.LeftMargin=cfg.RightMargin=cfg.TopMargin=cfg.BottomMargin=10
        with TemporaryDirectory() as folder:
            pdf=str(Path(folder)/'print.pdf')
            sh.ExportAsFixedFormat(0,pdf)
            with fitz.open(pdf) as doc:
                assert len(doc)==1
                page=doc[0]
                box=fitz.Rect()
                for _,bounds,*rest in page.get_bboxlog():
                    box |= fitz.Rect(bounds)
                page.get_pixmap(matrix=fitz.Matrix(2.5,2.5),clip=box+(-4,-4,4,4)).save(str(out/(target+'.png')))
        w.Close(False)
finally:
    x.Quit()
