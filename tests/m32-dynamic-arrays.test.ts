// SPDX-License-Identifier: MIT
// Microsoft documented behavior, not a claim of a locally executed Excel oracle:
// https://support.microsoft.com/en-us/excel/dynamic-array-formulas-and-spilled-array-behavior
// https://support.microsoft.com/en-us/excel/spilled-range-operator
// https://support.microsoft.com/en-us/excel/functions/filter-function
// https://support.microsoft.com/en-us/excel/functions/sequence-function
// https://support.microsoft.com/en-us/excel/functions/sort-function
// https://support.microsoft.com/en-us/excel/functions/sortby-function
// https://support.microsoft.com/en-us/excel/functions/unique-function
import test from 'node:test';
import assert from 'node:assert/strict';
import {CancellationToken,OfficeError} from '@office-ex/contracts';
import type {CellValue} from '@office-ex/core';
import {WorkbookCalculator,calculationKey,type CalculationWorkbook,type CalculationCell} from '../packages/sheets/src/calculation.js';
import {parseFormula,serializeFormula,localizeFormula,formulaIsSupported,canonicalFunctionName} from '../packages/sheets/src/formula.js';

const number=(value:number):CellValue=>({kind:'number',value});
const text=(value:string):CellValue=>({kind:'string',value});
const formula=(source:string):CellValue=>({kind:'formula',source});
const error=(value:Extract<CellValue,{kind:'error'}>['value']):CellValue=>({kind:'error',value});
function workbook(values:Record<string,CellValue>={},extra:Partial<CalculationWorkbook['sheets'][number]>={}):CalculationWorkbook {
  return {kind:'sheets',documentId:'m32-arrays',sheets:[{id:'s',name:'Sheet 1',cells:Object.fromEntries(Object.entries(values).map(([key,value])=>[key,{value}])),...extra}]};
}
function run(source:string,values:Record<string,CellValue>={}):CalculationCell {
  const doc=workbook({...values,'10:10':formula(source)});
  return new WorkbookCalculator().calculate(doc).get('s',10,10);
}
function grid(source:string,expected:unknown[][],values:Record<string,CellValue>={}){
  const result=run(source,values);assert.ok(result.array,`${source}: ${JSON.stringify(result)}`);
  const actual=Array.from({length:result.array.rows},(_,r)=>result.array!.values.slice(r*result.array!.columns,(r+1)*result.array!.columns).map(v=>v.kind==='blank'?null:v.value));
  assert.deepEqual(actual,expected,source);
}

test('M32 parser preserves rectangular literals, spill anchors and regional array delimiters',()=>{
  const source='={1,-2.5,TRUE;"a,b",#N/A,FALSE}';
  assert.deepEqual(parseFormula(serializeFormula(parseFormula(source))),parseFormula(source));
  for(const bad of ['={1,2;3}','={}','={1,,2}','={A1,2}','={{1}}'])assert.throws(()=>parseFormula(bad));
  assert.equal(serializeFormula(parseFormula("='Sheet 1'!$A1#")),"='Sheet 1'!$A1#");
  assert.equal(localizeFormula('=SUM({1.5,2;3,4})','de-DE'),'=SUMME({1,5\\2;3\\4})');
  assert.equal(serializeFormula(parseFormula('=SUMME({1,5\\2;3\\4})',{mode:'regional',locale:'de-DE'})),'=SUM({1.5,2;3,4})');
  assert.equal(canonicalFunctionName('_xlfn._xlws.FILTER'),'FILTER');
  assert.equal(canonicalFunctionName('_xlfn._xlws.UNKNOWN'),'_XLFN._XLWS.UNKNOWN');
  assert.equal(formulaIsSupported(parseFormula('=FILTER({1;2},{TRUE;FALSE})')),true);
});

test('M32 arrays perform scalar/row/column arithmetic, comparisons and error padding',()=>{
  grid('={1,2;3,4}+10',[[11,12],[13,14]]);
  grid('={1,2;3,4}+{10;20}',[[11,12],[23,24]]);
  grid('={1;2}*{10,20,30}',[[10,20,30],[20,40,60]]);
  grid('={1;2}+{10;20;30}',[[11],[22],['#N/A']]);
  grid('={1,2;3,4}>2',[[false,false],[true,true]]);
  grid('=-{1,-2}',[[-1,2]]);
  grid('={1,2}/{0,2}',[['#DIV/0!',1]]);
  grid('={"a";"B"}&{1,2}',[['a1','a2'],['B1','B2']]);
});

test('M32 SEQUENCE and TRANSPOSE retain zero, negative steps and documented empty errors',()=>{
  grid('=SEQUENCE(2,3,10,-2)',[[10,8,6],[4,2,0]]);
  grid('=SEQUENCE(,3)',[[1,2,3]]);
  grid('=SEQUENCE(2,2,0,0)',[[0,0],[0,0]]);
  grid('=TRANSPOSE({1,2,3;4,5,6})',[[1,4],[2,5],[3,6]]);
  for(const [source,value] of [['=SEQUENCE(0)','#CALC!'],['=SEQUENCE(-1)','#VALUE!'],['=SEQUENCE()','#VALUE!'],['=SEQUENCE(,)','#VALUE!']] as const){
    assert.deepEqual(run(source).value,error(value),source);
  }
});

test('M32 FILTER handles rows, columns, masks, empty fallbacks and selected errors',()=>{
  grid('=FILTER({1,10;2,20;3,30},{TRUE;FALSE;TRUE})',[[1,10],[3,30]]);
  grid('=FILTER({1,2,3;4,5,6},{0,1,1})',[[2,3],[5,6]]);
  grid('=FILTER({1;2;3},({1;2;3}>1)*({1;2;3}<3))',[[2]]);
  assert.deepEqual(run('=FILTER({1;2},{FALSE;FALSE},"empty")').value,text('empty'));
  assert.deepEqual(run('=FILTER({1;2},{FALSE;FALSE})').value,error('#CALC!'));
  assert.deepEqual(run('=FILTER({1;2},{TRUE;#N/A})').value,error('#N/A'));
  assert.deepEqual(run('=FILTER({1,2;3,4},{TRUE;FALSE;TRUE})').value,error('#VALUE!'));
  grid('=FILTER({#N/A;2},{FALSE;TRUE})',[[2]]);
  grid('=FILTER({1;2},{FALSE;FALSE},{7,8})',[[7,8]]);
  grid('=FILTER({1;2},{TRUE;FALSE},FUTUREFUNCTION(1))',[[1]]);
});

test('M32 SORT/SORTBY/UNIQUE compose with stable rows, column mode and exactly_once',()=>{
  grid('=SORT({3,"c";1,"a";2,"b"})',[[1,'a'],[2,'b'],[3,'c']]);
  grid('=SORT({3,1,2;30,10,20},1,-1,TRUE)',[[3,2,1],[30,20,10]]);
  grid('=SORTBY({"a",1;"b",2;"c",3},{2;1;1},1,{1;1;2},-1)',[['c',3],['b',2],['a',1]]);
  grid('=UNIQUE({1,"a";1,"A";2,"b"})',[[1,'a'],[2,'b']]);
  grid('=UNIQUE({1;2;1;3},FALSE,TRUE)',[[2],[3]]);
  grid('=UNIQUE({1,1,2;3,3,4},TRUE)',[[1,2],[3,4]]);
  grid('=SORT(UNIQUE({3;1;2;1}))',[[1],[2],[3]]);
  assert.deepEqual(run('=UNIQUE({1;1},FALSE,TRUE)').value,error('#CALC!'));
  assert.deepEqual(run('=SORTBY({1;2},{1,2})').value,error('#VALUE!'));
  assert.deepEqual(run('=SORT({1,2;3,4},3)').value,error('#VALUE!'));
});

test('M32 array-aware scalar functions, branches and aggregations preserve error/pending types',()=>{
  grid('=ROUND({1.25,2.46},1)',[[1.3,2.5]]);
  grid('=DATE(2024,{1,2},1)',[[45292,45323]]);
  grid('=IF({TRUE;FALSE},{1,2},{3,4})',[[1,2],[3,4]]);
  grid('=IF({TRUE;TRUE},{1;2},FUTUREFUNCTION(1))',[[1],[2]]);
  grid('=IFERROR({1,#DIV/0!},9)',[[1,9]]);
  grid('=IFNA({#N/A,#DIV/0!},0)',[[0,'#DIV/0!']]);
  assert.deepEqual(run('=SUM({1,2;3,4})').value,number(10));
  assert.deepEqual(run('=SUMPRODUCT({1;2;3},{4;5;6})').value,number(32));
  assert.deepEqual(run('=SUM(IF(ISERROR(A1:A3),"",A1:A3))',{'1:1':number(1),'2:1':error('#N/A'),'3:1':number(3)}).value,number(4));
  assert.deepEqual(run('=TYPE({1,2})').value,number(64));
  assert.equal(run('=IFNA(FILTER(A1:A2,{TRUE;TRUE}),0)',{'1:1':formula('=FUTUREFUNCTION(1)')}).state,'stale');
});

test('M32 INDEX row/column slices and XLOOKUP array results use the same spill values',()=>{
  grid('=INDEX({1,2;3,4},0,2)',[[2],[4]]);
  grid('=INDEX({1,2;3,4},2,0)',[[3,4]]);
  grid('=INDEX({1,2;3,4},0,0)',[[1,2],[3,4]]);
  grid('=XLOOKUP(2,{1;2;3},{10,11;20,21;30,31})',[[20,21]]);
  grid('=XLOOKUP(2,{1,2,3},{10,20,30;11,21,31})',[[20],[21]]);
  grid('=XLOOKUP({1;3},{1;2;3},{10;20;30})',[[10],[30]]);
  grid('=XMATCH({1,3},{1;2;3})',[[1,3]]);
  grid('=XLOOKUP(1,{1},{10,20})',[[10,20]]);
  grid('=XLOOKUP(1,{1},{10;20})',[[10],[20]]);
  grid('=CHOOSE({1,2},{10;20},{30;40})',[[10,30],[20,40]]);
  grid('=CHOOSE({1,3},7,9)',[[7,'#VALUE!']]);
  assert.deepEqual(run('=XLOOKUP(2,{1;2;3},{10;20;30},,0,2)').value,number(20));
  assert.deepEqual(run('=XLOOKUP(2,{3;2;1},{30;20;10},,0,-2)').value,number(20));
});

test('M32 lookup integration keeps sparse blank gaps lazy and does not launder unsupported caches',()=>{
  const values={'1:1':number(1),'3:1':formula('=FUTUREFUNCTION(1)'),'2:2':number(20)};
  assert.deepEqual(run('=XLOOKUP(,A1:A3,B1:B3)',values).value,number(20));
  assert.deepEqual(run('=COUNTA(XLOOKUP(1,A1:A1,B1:B1))',{'1:1':number(1)}).value,number(0));
  assert.deepEqual(run('=XLOOKUP(3,{1;#VALUE!;3},{10;20;30})').value,number(30));
  for(const source of ['=SEQUENCE(2.9999999)','=SORT({"ä";"z"})','=SORTBY({1;2},{"a-b";"ab"})','=XLOOKUP({1;2},{1;2},{10,11;20,21})','=IFNA(XMATCH("a",{"a";"b"},3),0)']){
    const doc=workbook({'10:10':formula(source)}),key=calculationKey('s',10,10);
    const result=new WorkbookCalculator().calculate(doc,{cachedValues:new Map([[key,{kind:'number',value:99}]])});
    assert.equal(result.get('s',10,10).state,'unsupported',source);assert.deepEqual(result.get('s',10,10).value,number(99));assert.equal(result.spills.size,0);
  }
  assert.deepEqual(run('=ROUND({1,2})').value,error('#VALUE!'));
});

test('M32 sparse extrema reduce the unresolved matched-blank profile only when the result cannot change',()=>{
  assert.deepEqual(run('=MAXIFS(A1:A3,B1:B3,1)',{'1:1':number(5),'1:2':number(1),'2:2':number(1)}).value,number(5));
  assert.deepEqual(run('=MINIFS(A1:A3,B1:B3,1)',{'1:1':number(-5),'1:2':number(1),'2:2':number(1)}).value,number(-5));
  assert.deepEqual(run('=MINIFS(A1:A3,B1:B3,1)',{'2:2':number(1)}).value,number(0));
  assert.equal(run('=MAXIFS(A1:A3,B1:B3,1)',{'1:1':number(-5),'1:2':number(1),'2:2':number(1)}).state,'unsupported');
  assert.equal(run('=MINIFS(A1:A3,B1:B3,1)',{'1:1':number(5),'1:2':number(1),'2:2':number(1)}).state,'unsupported');
});

test('M32 spill results are derived, readable through ordinary references and stable across shrink/grow',()=>{
  const calculator=new WorkbookCalculator();
  const first=workbook({'1:4':formula('=A2+SUM(A1#)'),'1:5':formula('=SUM(A2:A3)'),'1:1':formula('=SEQUENCE(3)')});
  const source=JSON.stringify(first),a=calculator.calculate(first);
  assert.equal(JSON.stringify(first),source);
  assert.deepEqual(a.get('s',1,4).value,number(8));assert.deepEqual(a.get('s',1,5).value,number(5));
  assert.deepEqual(a.get('s',3,1).value,number(3));
  assert.deepEqual(a.get('s',3,1).spill,{anchor:{sheetId:'s',row:1,column:1},rowOffset:2,columnOffset:0,rows:3,columns:1});
  assert.equal(a.spills.get(calculationKey('s',1,1))?.rows,3);
  const smaller=workbook({'1:4':formula('=A2+SUM(A1#)'),'1:5':formula('=SUM(A2:A3)'),'1:1':formula('=SEQUENCE(1)')});
  const b=calculator.calculate(smaller);assert.deepEqual(b.get('s',3,1).value,{kind:'blank'});assert.deepEqual(b.get('s',1,4).value,number(1));
  const c=calculator.calculate(first);assert.deepEqual(c.get('s',3,1).value,number(3));
  const cached=calculator.calculate(first);assert.equal(cached.computedCells,0);assert.deepEqual(cached.get('s',2,1).value,number(2));
});

test('M32 blocked spills do not overwrite source; edits, merges, tables and grid boundaries invalidate them',()=>{
  const calculator=new WorkbookCalculator();
  for(const value of [number(0),text(''),formula('=""')]){
    const blocked=workbook({'1:1':formula('=SEQUENCE(2)'),'2:1':value,'1:4':formula('=SUM(A1#)')});
    const r=calculator.calculate(blocked);assert.deepEqual(r.get('s',1,1).value,error('#SPILL!'));assert.deepEqual(r.get('s',1,4).value,error('#SPILL!'));assert.equal(r.spills.size,0);
    assert.equal(blocked.sheets[0]!.cells['2:1']!.value,value);
  }
  const plain=workbook({'1:1':formula('=SEQUENCE(2)'),'2:1':{kind:'blank'}});
  assert.deepEqual(calculator.calculate(plain).get('s',2,1).value,number(2));
  for(const extra of [{merges:[{row:2,column:1,rowCount:1,columnCount:2}]},{tables:[{range:{row:2,column:1,rowCount:1,columnCount:2}}]}]){
    const changed={...plain,sheets:[{...plain.sheets[0]!,...extra}]};
    assert.deepEqual(calculator.calculate(changed).get('s',1,1).value,error('#SPILL!'));
    assert.deepEqual(calculator.calculate(plain).get('s',2,1).value,number(2));
  }
  assert.deepEqual(calculator.calculate(plain,{maxRows:1}).get('s',1,1).value,error('#SPILL!'));
  assert.deepEqual(calculator.calculate(plain).get('s',2,1).value,number(2));
});

test('M32 arrays track chained spills, cross-sheet reads and derived circular references',()=>{
  const values={'1:1':formula('=SEQUENCE(3)'),'1:4':formula('=FILTER(A1#,A1#>1)'),'1:7':formula('=SUM(D1#)')};
  const r=new WorkbookCalculator().calculate(workbook(values));assert.deepEqual(r.get('s',1,7).value,number(5));
  const doc=workbook({'1:1':formula('=SEQUENCE(2)')});
  const other={id:'t',name:'Other',cells:{'1:1':{value:formula("=SUM('Sheet 1'!A1#)+'Sheet 1'!A2")}}};
  assert.deepEqual(new WorkbookCalculator().calculate({...doc,sheets:[...doc.sheets,other]}).get('t',1,1).value,number(5));
  const cycle=new WorkbookCalculator().calculate(workbook({'1:1':formula('=SEQUENCE(2)+A2')}));
  assert.equal(cycle.get('s',1,1).reason,'cycle');assert.deepEqual(cycle.get('s',1,1).value,error('#REF!'));assert.equal(cycle.spills.size,0);
  const indirect=new WorkbookCalculator().calculate(workbook({'1:1':formula('=SEQUENCE(2)+C1'),'1:3':formula('=A2')}));
  assert.equal(indirect.get('s',1,1).reason,'cycle');assert.equal(indirect.get('s',1,3).reason,'cycle');
});

test('M32 previews reuse the completed result with independent budgets, no allocation or expired deadline',()=>{
  let now=0;const calculator=new WorkbookCalculator(),doc=workbook({'1:1':formula('=SEQUENCE(3)')});
  const result=calculator.calculate(doc,{now:()=>now,deadline:1000,maxSteps:10000});const before=[...result.cells];
  now=100000;
  const preview=result.evaluate('s','=A1#*2');assert.deepEqual(preview.array?.values,[number(2),number(4),number(6)]);
  assert.equal(preview.spill,undefined);assert.deepEqual([...result.cells],before);
  assert.deepEqual(result.evaluate('s','=A1+1',{row:1,column:1}),{state:'error',value:error('#REF!'),reason:'cycle'});
  assert.equal(result.evaluate('s','=FUTUREFUNCTION(1)').state,'unsupported');
  assert.throws(()=>result.evaluate('s','=SEQUENCE(1000,1000)'),(error:unknown)=>error instanceof OfficeError&&error.code==='limit');
  assert.deepEqual(result.evaluate('s','=SUM(A1#)').value,number(6));
  assert.deepEqual([...result.cells],before);
  const dependencies=new WorkbookCalculator().calculate(workbook({'1:1':number(1),'1:2':formula('=A1+1'),'1:3':formula('=IF(FALSE,A1,7)')}));
  assert.equal(dependencies.evaluate('s','=B1',{row:1,column:1}).reason,'cycle');
  assert.deepEqual(dependencies.evaluate('s','=C1',{row:1,column:1}).value,number(7));
  assert.deepEqual(dependencies.get('s',1,2).value,number(2));
});

test('M32 budgets and cancellation remain transactional for array allocation and sparse scalar workbooks',()=>{
  const calculator=new WorkbookCalculator(),doc=workbook({'1:1':formula('=SEQUENCE(2)')});calculator.calculate(doc);
  for(const source of ['=SEQUENCE(1000,1000)','=SEQUENCE(1048576,16384)']){
    assert.throws(()=>calculator.calculate(workbook({'1:1':formula(source)}),{maxSteps:3000}),(e:unknown)=>e instanceof OfficeError&&e.code==='limit');
  }
  const token=new CancellationToken();token.cancel();assert.throws(()=>calculator.calculate(doc,{cancellation:token}));
  assert.deepEqual(calculator.calculate(doc).get('s',2,1).value,number(2));
  assert.throws(()=>calculator.calculate(workbook({'1:1':formula('=SEQUENCE(11)')}),{maxArrayCells:10}),(e:unknown)=>e instanceof OfficeError&&e.code==='limit');
  const sparse=new WorkbookCalculator().calculate(workbook({'1:1':number(1),'1048576:1':number(3),'1:2':formula('=SUM(A:A)')}),{maxSteps:500});
  assert.deepEqual(sparse.get('s',1,2).value,number(4));assert.ok(sparse.steps<500);
});
