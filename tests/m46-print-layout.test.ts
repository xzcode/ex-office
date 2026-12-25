// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetsDocument,type SheetPrintSettings} from '@office-ex/core';
import {layoutSheetsPrint,changeSheetPrintSettings,PRINT_PAPERS,DEFAULT_PRINT_MARGINS,setCells,insertRows,renameSheet} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc,writeZip} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';
function fixture(){
 const d=createDocument('sheets','m46','Print report'),sh=d.sheets[0]!;sh.name="Sales, Q1";
 sh.cells['1:1']={value:{kind:'string',value:'Title'}};sh.cells['1:2']={value:{kind:'string',value:'Amount'}};
 for(let row=2;row<=8;row++){sh.cells[row+':1']={value:{kind:'string',value:'Row '+row}};sh.cells[row+':2']={value:{kind:'number',value:row}};}
 sh.cells['8:3']={value:{kind:'formula',source:'=SUM(B2:B8)'}};
 return d;
}
const settings:SheetPrintSettings={paper:'a4',orientation:'landscape',margins:{...DEFAULT_PRINT_MARGINS},area:{row:1,column:1,rowCount:8,columnCount:3},repeatRows:{first:1,last:1},rowBreaks:[5],columnBreaks:[3],gridLines:true,headings:true,header:'Report &A',footer:'&P / &N'};
const doc=(s:DocumentSession)=>s.snapshot().document as SheetsDocument;
test('M46 automatic and explicit page boundaries, repeated row titles, page order, header/footer fields',()=>{
 const s=new DocumentSession(fixture());s.execute(changeSheetPrintSettings(s.snapshot(),'sheet-1',settings));
 const p=layoutSheetsPrint(s.snapshot()).pages;assert.equal(p.length,4);
 assert.equal(p[0]!.width,PRINT_PAPERS.a4.height);assert.equal(p[0]!.height,PRINT_PAPERS.a4.width);
 assert.deepEqual(p.map(p=>p.rows.map(r=>r.index)),[[1,2,3,4],[1,5,6,7,8],[1,2,3,4],[1,5,6,7,8]]);
 assert.deepEqual(p.map(p=>p.columns.map(c=>c.index)),[[1,2],[1,2],[3],[3]]);
 assert.equal(p[3]!.footer,'4 / 4');assert.equal(p[0]!.header,'Report Sales, Q1');
 assert.equal(p[3]!.cells.find(c=>c.row===8&&c.column===3)?.text,'35');
 s.execute(changeSheetPrintSettings(s.snapshot(),'sheet-1',{...settings,order:'overThenDown'}));
 assert.deepEqual(layoutSheetsPrint(s.snapshot()).pages.map(p=>p.columns.map(c=>c.index)),[[1,2],[3],[1,2],[3]]);
});
test('M46 fit-to-page, repeat columns, hidden dimensions and print area',()=>{
 const d=fixture(),sh=d.sheets[0]!;sh.columns['2']={hidden:true};sh.rows['4']={hidden:true};sh.columns['3']={width:800*9525};
 sh.print={paper:'letter',area:{row:2,column:3,rowCount:7,columnCount:1},repeatRows:{first:1,last:1},repeatColumns:{first:1,last:1},fit:{width:1,height:1}};
 const page=layoutSheetsPrint(new DocumentSession(d).snapshot()).pages[0]!;
 assert.equal(page.width,PRINT_PAPERS.letter.width);assert.ok(page.scale<1);
 assert.deepEqual(page.columns.map(c=>c.index),[1,3]);assert.ok(!page.rows.some(r=>r.index===4));
 assert.equal(page.rows[0]!.repeated,true);
 assert.equal(page.columns[0]!.repeated,true);
});
test('M46 merge ownership and crossing page guard, unsupported rich and graphic profiles',()=>{
 const d=fixture();d.sheets[0]!.merges=[{row:1,column:1,rowCount:1,columnCount:2}];delete d.sheets[0]!.cells['1:2'];
 d.sheets[0]!.print={paper:'a4',area:{row:1,column:1,rowCount:8,columnCount:3}};
 let p=layoutSheetsPrint(new DocumentSession(d).snapshot()).pages[0]!;assert.equal(p.cells.find(c=>c.row===1&&c.column===1)!.width,208*9525);assert.ok(!p.cells.some(c=>c.row===1&&c.column===2));
 d.sheets[0]!.print.columnBreaks=[2];assert.throws(()=>layoutSheetsPrint(new DocumentSession(d).snapshot()),/merged cell crosses/i);
});
test('M46 native print settings roundtrip, source-only edits, workbook name change and print metadata reset',()=>{
 const s=new DocumentSession(fixture()),base=writeSheetsXlsx(doc(s));s.execute(changeSheetPrintSettings(s.snapshot(),'sheet-1',{...settings,repeatColumns:{first:1,last:1}}));
 const bytes=saveSheetsXlsx(base,doc(s)),o=openSheetsXlsx(bytes,'m46');assert.deepEqual(o.document.sheets[0]!.print,doc(s).sheets[0]!.print);
 assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 const main=new TextDecoder().decode(openOpc(bytes).parts.get('xl/workbook.xml')!);
 assert.match(main,/_xlnm.Print_Area/);assert.match(main,/_xlnm.Print_Titles/);
 assert.throws(()=>writeLegacyXls(doc(s)),/print settings/i);assert.throws(()=>insertRows(s.snapshot(),'sheet-1',2),/print ranges/i);
 s.execute(setCells(s.snapshot(),'sheet-1',[{row:2,column:2,cell:{value:{kind:'number',value:99}}}]));
 const edited=saveSheetsXlsx(bytes,doc(s));assert.deepEqual(openSheetsXlsx(edited,'m46').document.sheets[0]!.print,doc(s).sheets[0]!.print);
 s.execute(renameSheet(s.snapshot(),'sheet-1','New Sales'));const renamed=saveSheetsXlsx(edited,doc(s));assert.deepEqual(openSheetsXlsx(renamed,'m46').document.sheets[0]!.print,doc(s).sheets[0]!.print);
 s.execute(changeSheetPrintSettings(s.snapshot(),'sheet-1',undefined));assert.equal(openSheetsXlsx(saveSheetsXlsx(renamed,doc(s)),'m46').document.sheets[0]!.print,undefined);
});
test('M46 native fit, header/footer and unrepresented setup is protected',()=>{
 const s=new DocumentSession(fixture());s.execute(changeSheetPrintSettings(s.snapshot(),'sheet-1',{paper:'a3',fit:{width:1,height:0},header:'A && B &P',footer:'&A'}));
 const bytes=writeSheetsXlsx(doc(s)),o=openSheetsXlsx(bytes,'m46');assert.deepEqual(o.document.sheets[0]!.print,doc(s).sheets[0]!.print);
 const parts=new Map(openOpc(bytes).parts),path='xl/worksheets/sheet1.xml',xml=new TextDecoder().decode(parts.get(path)!);parts.set(path,new TextEncoder().encode(xml.replace('paperSize="8"','paperSize="8" blackAndWhite="1"')));
 assert.throws(()=>openSheetsXlsx(writeZip(parts),'m46'),/print setup/i);
 assert.throws(()=>layoutSheetsPrint(new DocumentSession(fixture()).snapshot()),/print-rules-unavailable/);
 validateCatalogs();
});
