// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession} from '@office-ex/core';
import {findCells,replaceFoundCells,parseFormula} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
function fixture(){
 const book=createDocument('sheets','find-workbook');
 book.sheets[0]!.cells={
  '1:1':{value:{kind:'string',value:'Alpha * alpha'},style:{bold:true}},
  '2:1':{value:{kind:'number',value:12},numberFormat:'0.00'},
  '3:2':{value:{kind:'formula',source:'=A2+12'}},
  '4:1':{value:{kind:'string',value:'ALPHA\n'}},
  '5:1':{value:{kind:'boolean',value:true}},
  '100000:3':{value:{kind:'string',value:'alpha'}},
 };
 book.sheets.push({id:'sheet-2',name:'Second',cells:{'1:2':{value:{kind:'string',value:'alpha'},style:{italic:true}},'2:2':{value:{kind:'number',value:123}},'3:2':{value:{kind:'error',value:'#VALUE!'}}},rows:{},columns:{},merges:[]});
 return new DocumentSession(book);
}
function book(session:DocumentSession){const b=session.snapshot().document;assert.equal(b.kind,'sheets');return b;}
test('Literal cell search, workbook order, case, whole contents and sparse coordinates',()=>{
 const s=fixture(),snap=s.snapshot();
 assert.deepEqual(findCells(snap,{query:'*'}).hits.map(h=>[h.sheetId,h.row,h.column]),[['sheet-1',1,1]]);
 assert.equal(findCells(snap,{query:'alpha'}).hits.length,4);
 assert.equal(findCells(snap,{query:'Alpha',matchCase:true}).hits.length,1);
 assert.equal(findCells(snap,{query:'alpha',wholeCell:true}).hits.length,2);
 assert.equal(findCells(snap,{query:'alpha',sheetId:'sheet-1'}).hits.length,3);
 const sources=findCells(snap,{query:'12'});
 assert.equal(sources.hits.length,3);assert.equal(sources.replaceable,2);
 assert.equal(sources.hits[1]!.replaceable,false);
 assert.throws(()=>findCells(snap,{query:''}));
 assert.throws(()=>findCells(snap,{query:'x',sheetId:'missing'}));
});
test('Replace across sheets is one reversible transaction with original style and literal string typing',()=>{
 const s=fixture(),before=s.snapshot(),plan=replaceFoundCells(before,{query:'alpha'},'=new');
 assert.equal(plan.changed,4);assert.equal(plan.skipped,0);assert.ok(plan.command);
 s.execute(plan.command);
 assert.deepEqual(book(s).sheets[0]!.cells['1:1'],{value:{kind:'string',value:'=new * =new'},style:{bold:true}});
 assert.deepEqual(book(s).sheets[1]!.cells['1:2'],{value:{kind:'string',value:'=new'},style:{italic:true}});
 assert.equal(s.historyUsage.items,1);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
 s.redo();assert.equal(book(s).sheets[0]!.cells['100000:3']!.value.kind,'string');
});
test('Numeric replacement preserves type and format; formulas are explicitly skipped; invalid plan does not mutate',()=>{
 const s=fixture(),before=s.snapshot();
 assert.throws(()=>replaceFoundCells(before,{query:'12'},'not numeric'));
 assert.deepEqual(s.snapshot(),before);
 const plan=replaceFoundCells(before,{query:'12'},'20');
 assert.equal(plan.changed,2);assert.equal(plan.skipped,1);assert.ok(plan.command);
 s.execute(plan.command);
 assert.deepEqual(book(s).sheets[0]!.cells['2:1'],{value:{kind:'number',value:20},numberFormat:'0.00'});
 assert.deepEqual(book(s).sheets[0]!.cells['3:2']!.value,{kind:'formula',source:'=A2+12'});
 assert.deepEqual(book(s).sheets[1]!.cells['2:2']!.value,{kind:'number',value:203});
});
test('Disjoint rich-text matches preserve untouched run styles and replacement is literal',()=>{
 const doc=createDocument('sheets','rich-find');
 doc.sheets[0]!.cells['1:1']={value:{kind:'string',value:'aa KEEP aa'},richText:[{text:'aa',style:{bold:true}},{text:' KEEP ',style:{italic:true}},{text:'aa',style:{underline:true}}]};
 const s=new DocumentSession(doc);
 const p=replaceFoundCells(s.snapshot(),{query:'aa'},'$&');
 assert.ok(p.command);s.execute(p.command);
 assert.deepEqual(book(s).sheets[0]!.cells['1:1']!.richText,[{text:'$&',style:{bold:true}},{text:' KEEP ',style:{italic:true}},{text:'$&',style:{underline:true}}]);
 assert.equal(replaceFoundCells(s.snapshot(),{query:'$&'},'$&').command,undefined);
 const output=writeSheetsXlsx(book(s));
 const imported=openSheetsXlsx(output,'find-reopen');
 assert.deepEqual(imported.document.sheets[0]!.cells['1:1']!.richText,book(s).sheets[0]!.cells['1:1']!.richText);
});
test('One-cell replacement cannot escape its selected sheet or target',()=>{
 const s=fixture(),p=replaceFoundCells(s.snapshot(),{query:'alpha'},'beta',{sheetId:'sheet-2',row:1,column:2});
 assert.equal(p.changed,1);assert.ok(p.command);s.execute(p.command);
 assert.equal((book(s).sheets[1]!.cells['1:2']!.value as {value:string}).value,'beta');
 assert.equal((book(s).sheets[0]!.cells['1:1']!.value as {value:string}).value,'Alpha * alpha');
 assert.equal(replaceFoundCells(s.snapshot(),{query:'alpha',sheetId:'sheet-1'},'x',{sheetId:'sheet-2',row:1,column:2}).command,undefined);
});

test('Ordinary replacement values and styles reopen from both native spreadsheet formats',()=>{
 const doc=createDocument('sheets','find-native');
 doc.sheets[0]!.cells={'1:1':{value:{kind:'string',value:'West'},style:{bold:true}},'2:1':{value:{kind:'number',value:12},numberFormat:'0.00'},'3:1':{value:{kind:'formula',source:'=A2+12'}}};
 const s=new DocumentSession(doc);
 for(const [query,replacement]of [['West','East'],['12','20']] as const){
  const plan=replaceFoundCells(s.snapshot(),{query},replacement);assert.ok(plan.command);s.execute(plan.command);
 }
 for(const [write,open]of [[writeSheetsXlsx,openSheetsXlsx],[writeLegacyXls,openLegacyXls]] as const){
  const cells=open(write(book(s)),doc.documentId,doc.title).document.sheets[0]!.cells;
  assert.equal(cells['1:1']?.value.kind,'string');assert.equal((cells['1:1']?.value as {value:string}).value,'East');
  assert.equal(cells['2:1']?.value.kind,'number');assert.equal((cells['2:1']?.value as {value:number}).value,20);
  assert.equal(cells['2:1']?.numberFormat,'0.00');
  const formula=cells['3:1']?.value;assert.ok(formula?.kind==='formula');assert.deepEqual(parseFormula(formula.source),parseFormula('=A2+12'));
 }
});
