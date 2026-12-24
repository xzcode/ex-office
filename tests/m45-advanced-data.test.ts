// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetsDocument,type CellValue} from '@office-ex/core';
import {splitDelimited,splitTextColumns,removeDuplicateRows,cleanDataText,consolidateData,flashFillData,goalSeek,simulateData,addSheet,setCells,protectWorksheet,setCellProtection,changeValidationRule,validateCellEditCommand,WorkbookCalculator,type DataArea,type DataCell} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';
const r=(row:number,column:number,rowCount=1,columnCount=1)=>({row,column,rowCount,columnCount});
const a=(row:number,column:number,rowCount=1,columnCount=1,sheetId='sheet-1'):DataArea=>({sheetId,range:r(row,column,rowCount,columnCount)});
const c=(row:number,column:number,sheetId='sheet-1'):DataCell=>({sheetId,row,column});
const str=(value:string):CellValue=>({kind:'string',value});
const num=(value:number):CellValue=>({kind:'number',value});
const formula=(source:string):CellValue=>({kind:'formula',source});
const doc=(s:DocumentSession)=>s.snapshot().document as SheetsDocument;
const value=(s:DocumentSession,row:number,column:number,sheetId='sheet-1')=>doc(s).sheets.find(sh=>sh.id===sheetId)!.cells[row+':'+column]?.value;
function fixture(rows:(string|number|CellValue|null)[][]):DocumentSession{
 const d=createDocument('sheets','m45');
 rows.forEach((row,i)=>row.forEach((v,j)=>{if(v!==null)d.sheets[0]!.cells[(i+1)+':'+(j+1)]={value:typeof v==='string'?str(v):typeof v==='number'?num(v):v};}));
 return new DocumentSession(d);
}
test('M45 delimited quotes, fixed-width Unicode split, output collision, literal text and undo',()=>{
 assert.deepEqual(splitDelimited('A,"B,C","D""E",',','),['A','B,C','D"E','']);
 assert.throws(()=>splitDelimited('"A"x',','),/quoted/i);assert.throws(()=>splitDelimited('"A',','),/unclosed/i);
 const s=fixture([['001,"East, West",=1+1'],['009,South,2']]),before=s.snapshot();
 const plan=splitTextColumns(before,a(1,1,2),c(1,1),{kind:'delimiter',delimiter:',',quoted:true});
 assert.equal(plan.detail,3);assert.deepEqual(plan.rows,[['001','East, West','=1+1'],['009','South','2']]);assert.deepEqual(s.snapshot(),before);
 s.execute(plan.command);assert.deepEqual(value(s,1,1),str('001'));assert.deepEqual(value(s,1,3),str('=1+1'));s.undo();assert.deepEqual(s.snapshot().document,before.document);
 const fixed=fixture([['甲😀乙ABC']]);fixed.execute(splitTextColumns(fixed.snapshot(),a(1,1),c(1,2),{kind:'fixed',cuts:[2,3]}).command);
 assert.deepEqual(value(fixed,1,2),str('甲😀'));assert.deepEqual(value(fixed,1,3),str('乙'));assert.deepEqual(value(fixed,1,4),str('ABC'));
 const occupied=fixture([['A,B','Keep']]);assert.throws(()=>splitTextColumns(occupied.snapshot(),a(1,1),c(1,1),{kind:'delimiter',delimiter:',',quoted:true}),/overwrite/i);
});
test('M45 duplicates retain the first record, type distinctions, styles and other columns',()=>{
 const s=fixture([['ID','Name'],['a','First',99],['A','Second',88],[1,'Numeric',77],['1','Text',66],['a','Third',55]]);
 s.execute(setCells(s.snapshot(),'sheet-1',[{row:4,column:2,cell:{value:str('Numeric'),style:{bold:true}}}]));
 const before=s.snapshot(),plan=removeDuplicateRows(before,a(1,1,6,2),[1],true,false);
 assert.equal(plan.detail,2);s.execute(plan.command);assert.deepEqual(value(s,2,2),str('First'));assert.deepEqual(value(s,3,1),num(1));assert.deepEqual(value(s,4,1),str('1'));assert.equal(value(s,5,2),undefined);
 assert.equal(doc(s).sheets[0]!.cells['3:2']!.style?.bold,true);assert.deepEqual(value(s,3,3),num(88));s.undo();assert.deepEqual(s.snapshot().document,before.document);
 const formulaSource=fixture([['x',formula('=1')],['x',2]]);assert.throws(()=>removeDuplicateRows(formulaSource.snapshot(),a(1,1,2,2),[1],false),/literal/i);
});
test('M45 cleaning preserves numeric data and formatting; rich text and locked cells protected',()=>{
 const s=fixture([['  A    B \t '],[4],['  c ']]);const snap=s.snapshot();s.execute(cleanDataText(snap,a(1,1,3),'trimClean').command);
 assert.deepEqual(value(s,1,1),str('A B'));assert.deepEqual(value(s,2,1),num(4));assert.deepEqual(value(s,3,1),str('c'));
 s.execute(protectWorksheet(s.snapshot(),'sheet-1','abc'));assert.throws(()=>cleanDataText(s.snapshot(),a(1,1,3),'upper'),/locked/i);
 const rich=fixture([['  text  ']]);rich.execute(setCells(rich.snapshot(),'sheet-1',[{row:1,column:1,cell:{value:str('  text  '),richText:[{text:'  text  ',style:{bold:true}}]}}]));assert.throws(()=>cleanDataText(rich.snapshot(),a(1,1),'trim'),/rich text/i);
});
test('M45 cross-sheet positional consolidation with verified labels and five aggregates',()=>{
 const s=fixture([['Name','Amount'],['East',10],['West',20]]);
 s.execute(addSheet(s.snapshot(),'Other','sheet-2'));s.execute(setCells(s.snapshot(),'sheet-2',[{row:1,column:1,cell:{value:str('Name')}},{row:1,column:2,cell:{value:str('Amount')}},{row:2,column:1,cell:{value:str('East')}},{row:2,column:2,cell:{value:num(30)}},{row:3,column:1,cell:{value:str('West')}},{row:3,column:2,cell:{value:num(40)}}]));
 const sources=[a(1,1,3,2),a(1,1,3,2,'sheet-2')],before=s.snapshot();
 for(const [method,expected]of [['sum',40],['average',20],['min',10],['max',30],['count',2]] as const){s.execute(consolidateData(s.snapshot(),sources,c(1,4),method,true,true).command);assert.deepEqual(value(s,2,5),num(expected));s.undo();}
 assert.deepEqual(s.snapshot().document,before.document);assert.throws(()=>consolidateData(s.snapshot(),sources,c(1,1),'sum',true,true),/overlap/i);
});
test('M45 example inference recognizes split, join, case and ambiguity without replacing examples',()=>{
 const s=fixture([['Alice Smith','Alice'],['Bob Jones','Bob'],['Carol White',null]]);
 s.execute(flashFillData(s.snapshot(),a(1,1,3),2).command);assert.deepEqual(value(s,3,2),str('Carol'));assert.deepEqual(value(s,1,2),str('Alice'));
 const join=fixture([['Alice','Smith','alice.smith'],['Bob','Jones','bob.jones'],['Carol','White',null]]);
 join.execute(flashFillData(join.snapshot(),a(1,1,3,2),3).command);assert.deepEqual(value(join,3,3),str('carol.white'));
 const ambiguous=fixture([['A','A'],['B','B'],['c d',null]]);
 assert.throws(()=>flashFillData(ambiguous.snapshot(),a(1,1,3),2),/ambiguous/i);
});
test('M45 goal seek performs actual repeated calculation, verifies convergence and does not mutate preview',()=>{
 const s=fixture([[2,3,formula('=A1*B1')]]),before=s.snapshot();
 const plan=goalSeek(before,c(1,3),c(1,1),30,0,20);
 assert.ok(Math.abs(plan.solution-10)<1e-7);assert.ok(Math.abs(plan.value-30)<1e-7);assert.deepEqual(s.snapshot(),before);
 s.execute(plan.command);const result=new WorkbookCalculator().calculate(doc(s)).get('sheet-1',1,3);assert.ok(result.value?.kind==='number'&&Math.abs(result.value.value-30)<1e-7);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);assert.throws(()=>goalSeek(s.snapshot(),c(1,3),c(1,1),100,0,10),/bracket/i);
 const jump=fixture([[0,formula('=IF(A1<0,-1,1)')]]);assert.throws(()=>goalSeek(jump.snapshot(),c(1,2),c(1,1),0,-1,1),/converge/i);
});
test('M45 one- and two-input static what-if tables preserve source and native values in XLS/XLSX',()=>{
 const s=fixture([[2,3,formula('=A1*B1')]]),before=s.snapshot();
 s.execute(simulateData(before,c(1,3),[{cell:c(1,1),values:[1,2,4]}],c(4,1)).command);
 assert.deepEqual(value(s,7,2),num(12));assert.deepEqual(value(s,1,1),num(2));
 s.execute(simulateData(s.snapshot(),c(1,3),[{cell:c(1,1),values:[2,4]},{cell:c(1,2),values:[3,5]}],c(4,4)).command);
 assert.deepEqual(value(s,6,6),num(20));assert.deepEqual(value(s,1,2),num(3));
 const d=doc(s),xlsx=writeSheetsXlsx(d),o=openSheetsXlsx(xlsx,'m45');assert.deepEqual(o.document.sheets[0]!.cells,d.sheets[0]!.cells);
 const xls=writeLegacyXls(d),legacy=openLegacyXls(xls,'m45');assert.deepEqual(legacy.document.sheets[0]!.cells['6:6']!.value,num(20));
 assert.throws(()=>simulateData(s.snapshot(),c(1,3),[{cell:c(1,1),values:[1,2]}],c(1,1),true),/overlap/i);
});
test('M45 standard cell-validation gate sees every affected output',()=>{
 const s=fixture([['A,B']]);s.execute(changeValidationRule(s.snapshot(),'sheet-1',undefined,{ranges:[r(1,2)],type:'list',formula1:'="X,Y"',allowBlank:false,showDropdown:true,showInputMessage:false,showErrorMessage:true,errorStyle:'stop'}));
 const plan=splitTextColumns(s.snapshot(),a(1,1),c(1,1),{kind:'delimiter',delimiter:',',quoted:true});
 const issues=validateCellEditCommand(s.snapshot(),plan.command);assert.equal(issues[0]?.column,2);assert.equal(issues[0]?.reason,'invalid');assert.deepEqual(value(s,1,1),str('A,B'));
 validateCatalogs();
});
