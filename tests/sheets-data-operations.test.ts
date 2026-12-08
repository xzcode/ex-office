// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession} from '@office-ex/core';
import {currentDataRegion,sortDataRows,filterDataRows,WorkbookCalculator,findCells,replaceFoundCells,exportTsv,parseFormula,type WorkbookSnapshot,type DataFilter} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';

function fixture(){
 const doc=createDocument('sheets','data-ops');
 const cells=doc.sheets[0]!.cells;
 cells['1:1']={value:{kind:'string',value:'Region'}};
 cells['1:2']={value:{kind:'string',value:'Amount'}};
 cells['1:3']={value:{kind:'string',value:'Total'}};
 for(const [row,name,num]of [[2,'East',10],[3,'West',30],[4,'East',20]] as const){
  cells[row+':1']={value:{kind:'string',value:name},style:{bold:row===3}};
  cells[row+':2']={value:{kind:'number',value:num},numberFormat:'0.00'};
  cells[row+':3']={value:{kind:'formula',source:'=B'+row+'*2+$H$1'}};
 }
 cells['5:1']={value:{kind:'string',value:'Empty key'}};
 cells['5:3']={value:{kind:'string',value:'Keep with blank'}};
 cells['1:8']={value:{kind:'number',value:1}};
 cells['7:1']={value:{kind:'string',value:'Separate'}};
 cells['1:4']={value:{kind:'blank'},style:{bold:true}};
 return new DocumentSession(doc);
}
const id='sheet-1',range={row:1,column:1,rowCount:5,columnCount:3};
function book(s:DocumentSession):WorkbookSnapshot{const d=s.snapshot().document;assert.equal(d.kind,'sheets');return d;}
const strings=(s:DocumentSession)=>[2,3,4,5].map(r=>(book(s).sheets[0]!.cells[r+':1']!.value as {value:string}).value);

test('Current region is bounded by empty rows/columns, ignoring styled blanks',()=>{
 const snap=fixture().snapshot();
 assert.deepEqual(currentDataRegion(snap,id,3,2),range);
 assert.deepEqual(currentDataRegion(snap,id,6,1),{row:6,column:1,rowCount:1,columnCount:1});
 assert.deepEqual(currentDataRegion(snap,id,1,8),{row:1,column:8,rowCount:1,columnCount:1});
 assert.throws(()=>currentDataRegion(snap,id,0,1));
});

test('Sort moves entire rows, formats and relative formulas; header, absolute refs, blanks and outside cells remain correct',()=>{
 const s=fixture(),before=s.snapshot();
 s.execute(sortDataRows(before,id,{range,keys:[{column:2,descending:true}],header:true}));
 const b=book(s),cells=b.sheets[0]!.cells;
 assert.deepEqual(strings(s),['West','East','East','Empty key']);
 assert.equal(cells['2:1']!.style?.bold,true);
 assert.equal(cells['3:2']!.numberFormat,'0.00');
 const v=cells['2:3']!.value;assert.equal(v.kind,'formula');assert.deepEqual(parseFormula(v.source),parseFormula('=B2*2+$H$1'));
 const calculated=new WorkbookCalculator().calculate(b);
 assert.deepEqual(calculated.get(id,2,3).value,{kind:'number',value:61});
 assert.deepEqual(calculated.get(id,3,3).value,{kind:'number',value:41});
 assert.deepEqual(cells['1:1'],before.document.kind==='sheets'?before.document.sheets[0]!.cells['1:1']:undefined);
 assert.deepEqual(cells['1:8'],{value:{kind:'number',value:1}});
 assert.equal((cells['5:3']!.value as {value:string}).value,'Keep with blank');
 assert.equal(s.historyUsage.items,1);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
 s.redo();assert.deepEqual(s.snapshot().document,b);
});

test('Multiple keys and calculated formula keys sort stably, with a fresh calculation required',()=>{
 const s=fixture(),snap=s.snapshot(),calculation=new WorkbookCalculator().calculate(book(s));
 const data={...range,rowCount:4};
 assert.throws(()=>sortDataRows(snap,id,{range:data,keys:[{column:3,descending:true}],header:true}));
 s.execute(sortDataRows(snap,id,{range:data,keys:[{column:1,descending:false},{column:3,descending:true}],header:true,calculation:calculation.cells}));
 assert.deepEqual(strings(s),['East','East','West','Empty key']);
 assert.deepEqual(book(s).sheets[0]!.cells['2:2']!.value,{kind:'number',value:20});
 assert.deepEqual(book(s).sheets[0]!.cells['3:2']!.value,{kind:'number',value:10});
 assert.throws(()=>sortDataRows(s.snapshot(),id,{range,keys:[{column:2,descending:false},{column:2,descending:true}],header:true}));
});

test('Sort rejects merged data and manually hidden rows without mutating the session',()=>{
 const doc=createDocument('sheets','sort-protected');
 doc.sheets[0]!.cells={'1:1':{value:{kind:'string',value:'Header'}},'2:1':{value:{kind:'number',value:2}},'3:1':{value:{kind:'number',value:1}}};
 doc.sheets[0]!.merges=[{row:2,column:1,rowCount:1,columnCount:2}];
 const s=new DocumentSession(doc),before=s.snapshot(),options={range:{row:1,column:1,rowCount:3,columnCount:2},keys:[{column:1,descending:false}],header:true};
 assert.throws(()=>sortDataRows(before,id,options));assert.deepEqual(s.snapshot(),before);
 const doc2=createDocument('sheets','sort-hidden');doc2.sheets[0]!.rows['2']={hidden:true};
 const t=new DocumentSession(doc2),b=t.snapshot();assert.throws(()=>sortDataRows(b,id,options));assert.deepEqual(t.snapshot(),b);
});

test('AND filter only projects rows; excluded rows are omitted from copy and search/replace',()=>{
 const s=fixture(),before=s.snapshot(),filter:DataFilter={range,criteria:[{column:1,operator:'equal',value:'east'},{column:2,operator:'greater',value:'15'}]};
 const result=filterDataRows(before,id,filter);
 assert.deepEqual([...result.hidden],[2,3,5]);assert.equal(result.matching,1);assert.equal(result.total,4);
 assert.deepEqual(s.snapshot(),before);assert.equal(s.historyUsage.items,0);
 const excludedRows=new Map([[id,result.hidden]]);
 assert.deepEqual(findCells(before,{query:'East',excludedRows}).hits.map(h=>h.row),[4]);
 const plan=replaceFoundCells(before,{query:'East',excludedRows},'North');
 assert.equal(plan.changed,1);assert.ok(plan.command);s.execute(plan.command);
 assert.deepEqual(book(s).sheets[0]!.cells['2:1']!.value,{kind:'string',value:'East'});
 const text=exportTsv(book(s),id,range,{excludedRows:result.hidden,formulas:true});
 assert.equal(text.split('\r\n').length,2);assert.match(text,/North\t20/);assert.doesNotMatch(text,/West|Empty key/);
 assert.throws(()=>filterDataRows(before,id,{range,criteria:[{column:2,operator:'less',value:'abc'}]}));
 assert.deepEqual([...filterDataRows(before,id,{range,criteria:[{column:2,operator:'blank',value:''}]}).hidden],[2,3,4]);
 assert.deepEqual([...filterDataRows(before,id,{range,criteria:[{column:1,operator:'contains',value:'as'}]}).hidden],[3,5]);
});

test('Sorted rows reopen correctly in XLS and XLSX; temporary filter does not change source bytes or hidden dimensions',()=>{
 const s=fixture();
 s.execute(sortDataRows(s.snapshot(),id,{range,keys:[{column:2,descending:false}],header:true}));
 const b=book(s),before=s.snapshot();
 const result=filterDataRows(before,id,{range,criteria:[{column:1,operator:'equal',value:'West'}]});
 assert.ok(result.hidden.size);assert.deepEqual(s.snapshot(),before);
 for(const [write,open] of [[writeSheetsXlsx,openSheetsXlsx],[writeLegacyXls,openLegacyXls]] as const){
  const cells=open(write(b),b.documentId,b.title).document.sheets[0]!.cells;
  assert.deepEqual(cells['2:2']!.value,{kind:'number',value:10});
  assert.deepEqual(cells['3:2']!.value,{kind:'number',value:20});
  assert.deepEqual(cells['4:2']!.value,{kind:'number',value:30});
  const formula=cells['3:3']!.value;assert.equal(formula.kind,'formula');assert.deepEqual(parseFormula(formula.source),parseFormula('=B3*2+$H$1'));
 }
 assert.deepEqual(b.sheets[0]!.rows,{});
});
