import {Workbook,SpreadsheetFile} from '@oai/artifact-tool';
const book=Workbook.create();
for(const name of ['Overview','Monthly','Pivot','Activity','Sales','Customer','Product','Period']){
 const sheet=book.worksheets.add(name);
 sheet.showGridLines=false;
 if(name==='Overview'){
  const banner=sheet.getRange('A1:L2');
  banner.merge();
  banner.values=[['   NORTHLINE    /    Retail performance                                    INR    •    2024 – 2025']];
  banner.format={fill:'#102942',font:{bold:true,color:'#FFFFFF',size:18},verticalAlignment:'center'};
 }
}
await (await SpreadsheetFile.exportXlsx(book)).save('src/template.xlsx');
