// SPDX-License-Identifier: MIT
// M36 original evaluator regressions, using Microsoft Support examples and bounded profiles.
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {OfficeError} from '@office-ex/contracts';
import {WorkbookCalculator,formulaToXlsx,formulaFromXlsx} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
const f=(source:string)=>({value:{kind:'formula' as const,source}});
function run(source:string,cells:Record<string,{value:CellValue}>={}){
 const doc=createDocument('sheets','m36-lambda'),s=doc.sheets[0]!;
 Object.assign(s.cells,cells,{'10:10':f(source)});
 return new WorkbookCalculator().calculate(doc).get(s.id,10,10);
}
function grid(source:string,expected:unknown[][]){
 const result=run(source),a=result.array;assert.ok(a,source+': '+JSON.stringify(result));
 assert.deepEqual(Array.from({length:a.rows},(_,r)=>a.values.slice(r*a.columns,(r+1)*a.columns).map(v=>v.kind==='blank'?null:v.value)),expected,source);
}
test('M36 MAP applies local lambdas to same-shaped arrays with lexical closure and typed errors',()=>{
 grid('=MAP({1,2;3,4},LAMBDA(x,x*x))',[[1,4],[9,16]]);
 grid('=MAP({1;2},{10;20},LAMBDA(x,y,x+y))',[[11],[22]]);
 grid('=LET(factor,3,MAP(SEQUENCE(2,2),LAMBDA(x,x*factor)))',[[3,6],[9,12]]);
 grid('=MAP({1;#N/A;2},LAMBDA(x,IFNA(x,0)))',[[1],[0],[2]]);
 assert.deepEqual(run('=MAP({1;2},LAMBDA(x,y,x+y))').value,{kind:'error',value:'#VALUE!'});
 assert.equal(run('=MAP({1;2},{3},LAMBDA(x,y,x+y))').state,'unsupported');
 assert.equal(run('=MAP({1;2},LAMBDA(x,FUTUREFUNCTION(x)))').state,'unsupported');
});
test('M36 REDUCE accumulates row-major with explicit or omitted initial value and reusable closures',()=>{
 assert.deepEqual(run('=REDUCE(0,{1,2;3,4},LAMBDA(acc,item,acc+item^2))').value,{kind:'number',value:30});
 assert.deepEqual(run('=REDUCE(,{1;2;3},LAMBDA(acc,item,acc+item))').value,{kind:'number',value:6});
 assert.deepEqual(run('=REDUCE("",{"A","B";"C","D"},LAMBDA(acc,item,acc&item))').value,{kind:'string',value:'ABCD'});
 assert.deepEqual(run('=LET(add,LAMBDA(acc,item,acc+item),REDUCE(0,SEQUENCE(4),add))').value,{kind:'number',value:10});
 grid('=REDUCE({0},{1;2;3},LAMBDA(acc,item,HSTACK(acc,item)))',[[0,1,2,3]]);
});
test('M36 SCAN preserves array shape and intermediate values',()=>{
 grid('=SCAN(0,{1,2;3,4},LAMBDA(acc,item,acc+item))',[[1,3],[6,10]]);
 grid('=SCAN(1,SEQUENCE(2,3),LAMBDA(acc,item,acc*item))',[[1,2,6],[24,120,720]]);
 grid('=SCAN("",{"a","b";"c","d"},LAMBDA(acc,item,acc&item))',[['a','ab'],['abc','abcd']]);
 assert.equal(run('=SCAN(,{1;2},LAMBDA(acc,item,acc+item))').state,'unsupported');
});
test('M36 BYROW and BYCOL pass correctly shaped local arrays',()=>{
 grid('=BYROW({1,2;3,4;5,6},LAMBDA(items,SUM(items)))',[[3],[7],[11]]);
 grid('=BYCOL({1,2;3,4;5,6},LAMBDA(items,MAX(items)))',[[5,6]]);
 grid('=BYROW({1,2;3,4},LAMBDA(items,INDEX(items,1,2)))',[[2],[4]]);
 assert.deepEqual(run('=BYROW({1;2},LAMBDA(x,y,x+y))').value,{kind:'error',value:'#VALUE!'});
});
test('M36 MAKEARRAY uses one-based coordinates and enforces cell and step budgets',()=>{
 grid('=MAKEARRAY(3,2,LAMBDA(rr,cc,rr*cc))',[[1,2],[2,4],[3,6]]);
 grid('=LET(scale,10,MAKEARRAY(2,2,LAMBDA(rr,cc,(rr+cc)*scale)))',[[20,30],[30,40]]);
 assert.deepEqual(run('=MAKEARRAY(0,2,LAMBDA(rr,cc,rr+cc))').value,{kind:'error',value:'#VALUE!'});
 const doc=createDocument('sheets','m36-limit');doc.sheets[0]!.cells['1:1']=f('=MAKEARRAY(100,100,LAMBDA(rr,cc,rr*cc))');
 assert.throws(()=>new WorkbookCalculator().calculate(doc,{maxArrayCells:100}),e=>e instanceof OfficeError&&e.code==='limit');
 assert.throws(()=>new WorkbookCalculator().calculate(doc,{maxSteps:50}),e=>e instanceof OfficeError&&e.code==='limit');
});
test('M36 composed higher-order functions and spill caches survive native XLSX roundtrip',()=>{
 const doc=createDocument('sheets','m36-native'),s=doc.sheets[0]!;
 s.cells['1:1']=f('=MAP(SEQUENCE(2,2),LAMBDA(x,x*2))');s.cells['4:1']=f('=REDUCE(0,A1#,LAMBDA(acc,item,acc+item))');
 const bytes=writeSheetsXlsx(doc),xml=new TextDecoder().decode(openOpc(bytes).parts.get('xl/worksheets/sheet1.xml'));
 assert.match(xml,/_xlfn.MAP\(_xlfn.SEQUENCE\(2,2\),_xlfn.LAMBDA\(_xlpm.x,_xlpm.x\*2\)\)/);
 const source=openSheetsXlsx(bytes,doc.documentId),cache=new Map(source.cachedValues);
 assert.deepEqual(source.document.sheets[0]!.cells['1:1'],s.cells['1:1']);assert.equal(source.document.sheets[0]!.cells['2:2'],undefined);
 assert.deepEqual(cache.get('sheet-1!2:2'),{kind:'number',value:8});assert.deepEqual(cache.get('sheet-1!4:1'),{kind:'number',value:20});
 assert.equal(formulaFromXlsx(formulaToXlsx('=MAP(SEQUENCE(3),LAMBDA(x,x*2))')),'=MAP(SEQUENCE(3),LAMBDA(x,x*2))');
 assert.deepEqual(saveSheetsXlsx(bytes,source.document),bytes);
});
