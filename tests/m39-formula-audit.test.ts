// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetsDocument} from '@office-ex/core';
import {WorkbookCalculator,tracePrecedents,traceDependents,findFormulaIssues,insertRows,deleteRows,insertColumns,renameSheet,moveSheet,duplicateSheet,deleteSheet,fillCells,copyCells,calculationKey,parseFormula} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {validateCatalogs} from '@office-ex/i18n';
const n=(value:number)=>({value:{kind:'number' as const,value}});
const f=(source:string)=>({value:{kind:'formula' as const,source}});
const cell=(sheetId:string,row:number,column:number)=>({sheetId,row,column});
function fixture():SheetsDocument{
 const d=createDocument('sheets','m39-audit');d.sheets[0]!.name='Data';
 d.sheets.push({id:'sheet-2',name:'Other',cells:{},rows:{},columns:{},merges:[]});
 Object.assign(d.sheets[0]!.cells,{'1:1':n(10),'2:1':n(20),'3:1':n(30),'1:2':f('=SUM(Amounts)'),'2:2':f('=LET(Amounts,7,Amounts+1)')});
 d.sheets[1]!.cells['1:1']=f('=Subtotal+LocalRate');
 d.definedNames=[
  {name:'Amounts',source:'=Data!$A$1:$A$3'},
  {name:'Subtotal',source:'=SUM(Amounts)'},
  {name:'LocalRate',source:'=5'},
  {name:'LocalRate',sheetId:'sheet-2',source:'=10'},
  {name:'LocalInput',sheetId:'sheet-1',source:'=Data!$A$2'},
  {name:'DoubleIt',source:'=LAMBDA(x,x*2)'}
 ];
 return d;
}
const snapshot=(session:DocumentSession)=>session.snapshot().document as SheetsDocument;
test('M39 traces named, cross-sheet and whole-axis potential references without expanding ranges',()=>{
 const d=fixture();d.sheets[1]!.cells['2:1']=f('=SUM(Data!A:A)');
 const r=tracePrecedents(d,cell('sheet-2',1,1));
 assert.deepEqual(r.references,[{sheetId:'sheet-1',row:1,column:1,rowCount:3,columnCount:1,name:'Amounts'}]);assert.equal(r.incomplete,false);
 assert.deepEqual(tracePrecedents(d,cell('sheet-2',2,1)).references,[{sheetId:'sheet-1',row:1,column:1,rowCount:1048576,columnCount:1}]);
 assert.equal(tracePrecedents(d,cell('sheet-1',2,2)).references.length,0);
 const dependents=traceDependents(d,cell('sheet-1',2,1));
 assert.deepEqual(dependents.references.map(r=>[r.sheetId,r.row,r.column]),[['sheet-1',1,2],['sheet-2',1,1],['sheet-2',2,1]]);
});
test('M39 spill references use the calculated extent and unknown syntax is not reported complete',()=>{
 const d=fixture();d.sheets[0]!.cells['1:4']=f('=SEQUENCE(3)');d.sheets[1]!.cells['3:1']=f('=SUM(Data!D1#)');
 const c=new WorkbookCalculator().calculate(d);
 const trace=tracePrecedents(d,cell('sheet-2',3,1),c.cells);
 assert.deepEqual(trace.references,[{sheetId:'sheet-1',row:1,column:4,rowCount:3,columnCount:1,spill:true}]);
 assert.ok(traceDependents(d,cell('sheet-1',3,4),c.cells).references.some(r=>r.sheetId==='sheet-2'&&r.row===3));
 assert.equal(tracePrecedents(d,cell('sheet-2',3,1)).incomplete,true);
 d.sheets[1]!.cells['4:1']=f('=UNKNOWN_FUNCTION(1)');
 assert.equal(tracePrecedents(d,cell('sheet-2',4,1)).incomplete,true);
});
test('M39 error checking reports actual errors, cycles, stale and unsupported cells',()=>{
 const d=fixture();Object.assign(d.sheets[0]!.cells,{'1:5':f('=1/0'),'2:5':f('=E3'),'3:5':f('=E2'),'4:5':f('=UNSUPPORTEDFUNC(1)')});
 const c=new WorkbookCalculator().calculate(d);
 const issues=findFormulaIssues(d,c.cells).issues;
 assert.ok(issues.some(i=>i.row===1&&i.column===5&&i.detail==='#DIV/0!'));
 assert.ok(issues.some(i=>i.reason==='cycle'));
 assert.ok(issues.some(i=>i.row===4&&i.column===5&&i.state==='unsupported'));
 assert.ok(findFormulaIssues(d,undefined).issues.every(i=>i.state==='stale'));
});
test('M39 evaluation records actual lazy and lexical steps without mutating workbook',()=>{
 const d=fixture();d.sheets[0]!.cells['1:5']=f('=IF(TRUE,DoubleIt(5),1/0)');
 d.sheets[0]!.cells['2:5']=f('=LET(x,5,x+2)');
 const before=structuredClone(d),calc=new WorkbookCalculator();
 const c=calc.calculate(d,{traceCell:cell('sheet-1',1,5),maxDepth:96});
 assert.deepEqual(c.get('sheet-1',1,5).value,n(10).value);
 assert.ok(c.trace?.steps.some(s=>s.kind==='scalar'&&s.value?.kind==='number'&&s.value.value===10));
 assert.ok(!c.trace?.steps.some(s=>s.value?.kind==='error'));
 assert.ok(c.trace!.steps.at(-1)!.source.startsWith('=IF('));
 const letResult=calc.calculate(d,{traceCell:cell('sheet-1',2,5),maxDepth:96});
 assert.deepEqual(letResult.get('sheet-1',2,5).value,n(7).value);
 assert.ok(letResult.trace?.steps.some(s=>s.source==='=x'&&s.value?.kind==='number'&&s.value.value===5));
 assert.deepEqual(d,before);
});
test('M39 formula audit bounds large result lists and reports truncation',()=>{
 const d=fixture();for(let r=5;r<530;r++)d.sheets[0]!.cells[r+':2']=f('=$A$1');
 const t=traceDependents(d,cell('sheet-1',1,1));assert.equal(t.references.length,512);assert.equal(t.truncated,true);
});
test('M39 named ranges rebase on row/column insertion/deletion and undo',()=>{
 const session=new DocumentSession(fixture());
 session.execute(insertRows(session.snapshot(),'sheet-1',2,2));
 let doc=snapshot(session);
 assert.deepEqual(parseFormula(doc.definedNames!.find(n=>n.name==='Amounts')!.source),parseFormula('=Data!$A$1:$A$5'));
 assert.deepEqual(parseFormula(doc.definedNames!.find(n=>n.name==='LocalInput')!.source),parseFormula('=Data!$A$4'));
 assert.deepEqual(new WorkbookCalculator().calculate(doc).get('sheet-1',1,2).value,n(60).value);
 session.execute(insertColumns(session.snapshot(),'sheet-1',1,1));doc=snapshot(session);
 assert.deepEqual(parseFormula(doc.definedNames!.find(n=>n.name==='Amounts')!.source),parseFormula('=Data!$B$1:$B$5'));
 session.execute(deleteRows(session.snapshot(),'sheet-1',4,1));doc=snapshot(session);
 assert.equal(doc.definedNames!.find(n=>n.name==='LocalInput')!.source,'=#REF!');
 assert.deepEqual(new WorkbookCalculator().calculate(doc).get('sheet-1',1,3).value,n(40).value);
 session.undo();assert.deepEqual(new WorkbookCalculator().calculate(snapshot(session)).get('sheet-1',1,3).value,n(60).value);
});
test('M39 sheet rename, reorder, duplicate and delete preserve scope and native XLSX',()=>{
 const session=new DocumentSession(fixture());
 session.execute(renameSheet(session.snapshot(),'sheet-1','New Data'));
 let d=snapshot(session);assert.deepEqual(parseFormula(d.definedNames!.find(n=>n.name==='Amounts')!.source),parseFormula("='New Data'!$A$1:$A$3"));
 session.execute(duplicateSheet(session.snapshot(),'sheet-1','Copied Data','sheet-3'));
 d=snapshot(session);const local=d.definedNames!.find(n=>n.name==='LocalInput'&&n.sheetId==='sheet-3')!;
 assert.deepEqual(parseFormula(local.source),parseFormula("='Copied Data'!$A$2"));
 session.execute(moveSheet(session.snapshot(),'sheet-3',0));
 d=snapshot(session);const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,'m39-audit');
 assert.equal(opened.document.sheets[0]!.name,'Copied Data');
 assert.equal(opened.document.definedNames!.find(n=>n.name==='LocalInput'&&n.sheetId==='sheet-1')?.source,local.source);
 session.execute(deleteSheet(session.snapshot(),'sheet-1'));d=snapshot(session);
 assert.equal(d.definedNames!.find(n=>n.name==='Amounts')!.source,'=#REF!');
 assert.equal(d.definedNames!.some(n=>n.sheetId==='sheet-1'),false);
 assert.deepEqual(new WorkbookCalculator().calculate(d).get('sheet-2',1,1).value,{kind:'error',value:'#REF!'});
});
test('M39 fill and copy preserve named references; ambiguous cross-sheet local bindings are guarded',()=>{
 const session=new DocumentSession(fixture());
 session.execute(fillCells(session.snapshot(),'sheet-1',{row:1,column:2,rowCount:3,columnCount:1},'down'));
 assert.equal(snapshot(session).sheets[0]!.cells['3:2']!.value.kind,'formula');
 session.execute(copyCells(session.snapshot(),'sheet-1',{row:1,column:2,rowCount:1,columnCount:1},'sheet-2',3,2));
 const d=snapshot(session);assert.deepEqual(new WorkbookCalculator().calculate(d).get('sheet-2',3,2).value,n(60).value);
 assert.throws(()=>copyCells(session.snapshot(),'sheet-2',{row:1,column:1,rowCount:1,columnCount:1},'sheet-1',4,2),/scope/i);
 validateCatalogs();
});
