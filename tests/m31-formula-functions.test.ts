// SPDX-License-Identifier: MIT
// Expected semantic cases follow the Microsoft Support function definitions.
// This is a documented-behavior regression corpus, not captured Excel execution.
// https://support.microsoft.com/en-us/excel/functions/ifna-function
// https://support.microsoft.com/en-us/excel/functions/xlookup-function
// https://support.microsoft.com/en-us/excel/functions/xmatch-function
// https://support.microsoft.com/en-us/excel/functions/maxifs-function
// https://support.microsoft.com/en-us/excel/functions/minifs-function
import test from 'node:test';
import assert from 'node:assert/strict';
import {CancellationToken,OfficeError} from '@office-ex/contracts';
import {createDocument,DocumentSession,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,calculationKey,canonicalFunctionName,formulaIsSupported,parseFormula,serializeFormula,setCells,FUTURE_FUNCTIONS} from '@office-ex/sheets';

const number=(value:number):Extract<CellValue,{kind:'number'}>=>({kind:'number',value});
const text=(value:string):CellValue=>({kind:'string',value});
const bool=(value:boolean):CellValue=>({kind:'boolean',value});
const formula=(source:string):CellValue=>({kind:'formula',source});
const error=(value:Extract<CellValue,{kind:'error'}>['value']):CellValue=>({kind:'error',value});
function workbook(values:Record<string,CellValue>={}){
  const doc=createDocument('sheets','m31-formula-corpus');
  for(const [key,value]of Object.entries(values))doc.sheets[0]!.cells[key]={value};
  return doc;
}
function result(source:string,values:Record<string,CellValue>={}){
  const doc=workbook({...values,'1:26':formula(source)});
  return new WorkbookCalculator().calculate(doc).get(doc.sheets[0]!.id,1,26);
}
function expected(source:string,value:CellValue,values:Record<string,CellValue>={}){
  const r=result(source,values);
  assert.equal(r.state,value.kind==='error'?'error':'valid',source);
  assert.deepEqual(r.value,value,source);
}

test('M31 constant, scalar information and parity functions preserve input types',()=>{
  const fixtures:[string,CellValue][]=[
    ['=TRUE()',bool(true)],['=FALSE()',bool(false)],['=NA()',error('#N/A')],
    ['=N(4.5)',number(4.5)],['=N(TRUE)',number(1)],['=N(FALSE)',number(0)],['=N("4.5")',number(0)],['=N(A1)',number(0)],['=N(#REF!)',error('#REF!')],
    ['=T("word")',text('word')],['=T(123)',text('')],['=T(TRUE)',text('')],['=T(#N/A)',error('#N/A')],
    ['=TYPE(1)',number(1)],['=TYPE("1")',number(2)],['=TYPE(FALSE)',number(4)],['=TYPE(#DIV/0!)',number(16)],['=TYPE(A1)',number(1)],
    ['=ISNONTEXT("1")',bool(false)],['=ISNONTEXT(A1)',bool(true)],['=ISNONTEXT(#N/A)',bool(true)],
    ['=ISEVEN(-2.9)',bool(true)],['=ISODD(-3.9)',bool(true)],['=ISEVEN(0)',bool(true)],['=ISEVEN("word")',error('#VALUE!')],
    ['=ERROR.TYPE(#NULL!)',number(1)],['=ERROR.TYPE(#DIV/0!)',number(2)],['=ERROR.TYPE(#VALUE!)',number(3)],['=ERROR.TYPE(#REF!)',number(4)],
    ['=ERROR.TYPE(#NAME?)',number(5)],['=ERROR.TYPE(#NUM!)',number(6)],['=ERROR.TYPE(#N/A)',number(7)],['=ERROR.TYPE("#N/A")',error('#N/A')],
    ['=TRUE(1)',error('#VALUE!')],['=N()',error('#VALUE!')],['=TYPE(1,2)',error('#VALUE!')]
  ];
  for(const [source,value]of fixtures)expected(source,value);
  expected('=TYPE(A1:A2)',number(64));
  assert.equal(result('=N(FUTUREFUNCTION(1))').state,'unsupported');
});

test('M31 IFNA catches only typed N/A; IFERROR and IFNA retain empty-string values',()=>{
  expected('=IFNA(NA(),"missing")',text('missing'));
  expected('=IFNA(1/0,"missing")',error('#DIV/0!'));
  expected('=IFNA("#N/A",42)',text('#N/A'));
  expected('=IFNA(7,FUTUREFUNCTION(1))',number(7));
  expected('=IFNA(A1,"fallback")',text(''));
  expected('=IFNA(NA(),A1)',text(''));
  expected('=IFERROR(A1,7)',text(''));
  expected('=IFERROR(1/0,A1)',text(''));
  expected('=IFNA(1)',error('#VALUE!'));
  assert.equal(result('=IFNA(FUTUREFUNCTION(1),42)').state,'unsupported');
  assert.equal(result('=IFNA(A1,42)',{'1:1':formula('=FUTUREFUNCTION(1)')}).state,'stale');
});

test('M31 XOR counts parity, ignores referenced text, and propagates actual errors',()=>{
  const values={'1:1':bool(true),'2:1':bool(true),'3:1':bool(false),'4:1':text('TRUE')};
  expected('=XOR(A1:A4)',bool(false),values);
  expected('=XOR(A1:A4,1)',bool(true),values);
  expected('=XOR(TRUE,TRUE,TRUE)',bool(true));
  expected('=XOR(B1:B10)',error('#VALUE!'));
  expected('=XOR(TRUE,#VALUE!)',error('#VALUE!'));
  assert.equal(result('=XOR(TRUE,FUTUREFUNCTION(1))').state,'unsupported');
});

test('M31 CHOOSE selects and truncates scalar indexes without evaluating unrelated branches',()=>{
  expected('=CHOOSE(2.9,"one","two","three")',text('two'));
  expected('=CHOOSE(1,42,1/0)',number(42));
  expected('=CHOOSE(1,42,FUTUREFUNCTION(1))',number(42));
  expected('=SUM(CHOOSE(2,A1:A2,B1:B2))',number(7),{'1:1':number(100),'2:1':number(200),'1:2':number(3),'2:2':number(4)});
  for(const source of ['=CHOOSE(0,42)','=CHOOSE(-1,42)','=CHOOSE(2,42)','=CHOOSE(1)'])expected(source,error('#VALUE!'));
  assert.equal(result('=CHOOSE(FUTUREFUNCTION(1),42)').state,'unsupported');
});

test('M31 unimplemented INDEX reference forms remain uncomputed instead of fabricated errors',()=>{
  const r=result('=INDEX(A1:B2,1,2,1)',{'1:1':number(10),'1:2':number(20)});
  assert.equal(r.state,'unsupported');
  expected('=INDEX(A1:B2,1,2)',number(20),{'1:1':number(10),'1:2':number(20)});
});

test('M31 IFS and SWITCH return first matching values and protect unevaluated profiles',()=>{
  expected('=IFS(FALSE,"no",TRUE,"yes",TRUE,"later")',text('yes'));
  expected('=IFS(FALSE,42)',error('#N/A'));
  expected('=IFS(TRUE)',error('#VALUE!'));
  expected('=IFS("other",42)',error('#VALUE!'));
  expected('=IFS(TRUE,42,FALSE,1/0)',number(42));
  expected('=SWITCH(2,1,"one",2,"two","default")',text('two'));
  expected('=SWITCH("b","A",1,"B",2,3)',number(2));
  expected('=SWITCH(9,1,"one","default")',text('default'));
  expected('=SWITCH(9,1,"one")',error('#N/A'));
  expected('=SWITCH(1,1,42,2,1/0)',number(42));
  expected('=SWITCH(1)',error('#VALUE!'));
  // Eager scalar materialization does not turn unsupported input into a
  // verified result; ordinary errors in an unselected result are distinct.
  assert.equal(result('=IFS(TRUE,42,FALSE,FUTUREFUNCTION(1))').state,'unsupported');
  assert.equal(result('=SWITCH(1,1,42,2,FUTUREFUNCTION(1))').state,'unsupported');
});

test('M31 modern variance/deviation names use existing sample and population semantics',()=>{
  const values={'1:1':number(1),'2:1':number(2),'3:1':number(3),'4:1':number(4),'5:1':number(5),'6:1':text('9'),'7:1':bool(true)};
  for(const [source,value]of [['=VAR.S(A1:A7)',2.5],['=VAR.P(A1:A7)',2],['=STDEV.S(A1:A7)',Math.sqrt(2.5)],['=STDEV.P(A1:A7)',Math.sqrt(2)]] as const)expected(source,number(value),values);
  expected('=STDEV.S(1)',error('#DIV/0!'));
  expected('=VAR.P(1)',number(0));
  expected('=VAR.S(1,#N/A)',error('#N/A'));
});

test('M31 XLOOKUP defaults to exact, returns first/last matches and preserves typed results',()=>{
  const values={'1:1':text('Alpha'),'2:1':text('Beta'),'3:1':text('ALPHA'),'1:2':number(10),'2:2':bool(false),'3:2':text('last')};
  expected('=XLOOKUP("alpha",A1:A3,B1:B3)',number(10),values);
  expected('=XLOOKUP("alpha",A1:A3,B1:B3,,0,-1)',text('last'),values);
  expected('=XLOOKUP("Beta",A1:A3,B1:B3)',bool(false),values);
  expected('=XLOOKUP("none",A1:A3,B1:B3)',error('#N/A'),values);
  expected('=XLOOKUP("none",A1:A3,B1:B3,"fallback")',text('fallback'),values);
  expected('=XLOOKUP("alpha",A1:A3,B1:B3,FUTUREFUNCTION(1))',number(10),values);
  expected('=XLOOKUP("Beta",A1:A3,C1:C3)',number(0),values);
  expected('=XMATCH("alpha",A1:A3)',number(1),values);
  expected('=XMATCH("alpha",A1:A3,0,-1)',number(3),values);
  expected('=XLOOKUP("Alpha",A1:A3,B1:B2)',error('#VALUE!'),values);
  expected('=XMATCH("Alpha",A1:B3)',error('#VALUE!'),values);
});

test('M31 modern lookup uses literal default matching and explicit wildcard escapes',()=>{
  const values={'1:1':text('ant'),'2:1':text('a*'),'3:1':text('apple'),'4:1':text('a?'),'1:2':number(1),'2:2':number(2),'3:2':number(3),'4:2':number(4)};
  expected('=XLOOKUP("a*",A1:A4,B1:B4)',number(2),values);
  expected('=XLOOKUP("a*",A1:A4,B1:B4,,2)',number(1),values);
  expected('=XLOOKUP("a*",A1:A4,B1:B4,,2,-1)',number(4),values);
  expected('=XMATCH("a~*",A1:A4,2)',number(2),values);
  expected('=XMATCH("a~?",A1:A4,2)',number(4),values);
  expected('=XMATCH("APP*",A1:A4,2)',number(3),values);
});

test('M31 modern approximate lookup handles unsorted numeric vectors with both directions',()=>{
  const values={'1:1':number(30),'2:1':number(10),'3:1':number(20),'4:1':number(20),'1:2':number(300),'2:2':number(100),'3:2':number(200),'4:2':number(201)};
  expected('=XLOOKUP(25,A1:A4,B1:B4,,-1)',number(200),values);
  expected('=XLOOKUP(25,A1:A4,B1:B4,,-1,-1)',number(201),values);
  expected('=XLOOKUP(25,A1:A4,B1:B4,,1)',number(300),values);
  expected('=XMATCH(15,A1:A4,1)',number(3),values);
  expected('=XMATCH(5,A1:A4,-1)',error('#N/A'),values);
  expected('=XMATCH(20,A1:A4,0,-1)',number(4),values);
  expected('=XMATCH(20,A1:A4,7)',error('#VALUE!'),values);
  expected('=XMATCH(20,A1:A4,0,0)',error('#VALUE!'),values);
  expected('=XMATCH(20,A1:A4,1.5)',error('#VALUE!'),values);
});

test('M31 horizontal lookup and cross-sheet sources use actual relative coordinates',()=>{
  const doc=workbook({'2:2':number(5),'2:3':number(8),'2:4':number(13),'5:7':text('five'),'5:8':text('eight'),'5:9':text('thirteen')});
  doc.sheets[0]!.name='Source data';
  doc.sheets.push({id:'lookup-other',name:'Other data',rows:{},columns:{},merges:[],cells:{'1:1':{value:formula("=XLOOKUP(8,'Source data'!B2:D2,'Source data'!G5:I5)")},'2:1':{value:formula("=XMATCH(13,'Source data'!B2:D2)")}}});
  const result=new WorkbookCalculator().calculate(doc);
  assert.deepEqual(result.get('lookup-other',1,1).value,text('eight'));
  assert.deepEqual(result.get('lookup-other',2,1).value,number(3));
});

test('Modern lookup blanks, error keys and binary search produce typed values; unknown regex preserves cache',()=>{
  const values={'1:1':number(4),'3:1':number(6),'1:2':number(40),'2:2':number(50),'3:2':number(60)};
  expected('=XLOOKUP(,A1:A3,B1:B3)',number(50),values);
  expected('=XLOOKUP(0,A1:A3,B1:B3)',error('#N/A'),values);
  expected('=XMATCH(5,A1:A3,-1)',number(1),values);
  expected('=XLOOKUP(6,A1:A3,B1:B3)',number(60),{...values,'2:1':error('#VALUE!')});
  expected('=XLOOKUP(4,A1:A3,B1:B3)',number(40),{...values,'2:1':error('#VALUE!')});
  const sorted={...values,'2:1':number(5)};
  expected('=XLOOKUP(4,A1:A3,B1:B3,,0,2)',number(40),sorted);
  expected('=XMATCH(4,A1:A3,0,-2)',number(3),{...sorted,'1:1':number(6),'3:1':number(4)});
  assert.deepEqual(result('=XLOOKUP(4,A1:A3,B1:C3)',values).array,{rows:1,columns:2,values:[number(40),number(0)]});
  const doc=workbook({...values,'1:26':formula('=IFNA(XLOOKUP(4,A1:A3,B1:B3,,3),42)')});
  const key=calculationKey(doc.sheets[0]!.id,1,26),r=new WorkbookCalculator().calculate(doc,{cachedValues:new Map([[key,number(99)]])});
  assert.equal(r.get(doc.sheets[0]!.id,1,26).state,'unsupported');
  assert.deepEqual(r.get(doc.sheets[0]!.id,1,26).value,number(99));
});

test('M31 MAXIFS/MINIFS match multiple criteria, exact shapes, sparse no-match and all-negative maxima',()=>{
  const values={'1:1':number(-10),'2:1':number(-5),'3:1':number(8),'4:1':number(2),'1:2':text('North'),'2:2':text('NORTH'),'3:2':text('South'),'4:2':text('North'),'1:3':number(1),'2:3':number(1),'3:3':number(1),'4:3':number(2)};
  expected('=MAXIFS(A1:A4,B1:B4,"north",C1:C4,1)',number(-5),values);
  expected('=MINIFS(A1:A4,B1:B4,"N*")',number(-10),values);
  expected('=MAXIFS(A1:A4,B1:B4,"none")',number(0),values);
  expected('=MINIFS(A1:A4,B1:B3,"North")',error('#VALUE!'),values);
  expected('=MINIFS(A1:A4,C1:C4,D1)',number(0),values);
  expected('=MAXIFS(A:A,B:B,"absent")',number(0),values);
  expected('=MAXIFS(A1:A4)',error('#VALUE!'),values);
  expected('=MINIFS(A1:A5,B1:B5,"")',number(0),values);
});

test('M31 sparse full-column lookups and criteria stay bounded; changes and undo invalidate results',()=>{
  const doc=workbook({'1:1':number(7),'1048576:1':number(9),'1:2':number(70),'1048576:2':number(90),'1:26':formula('=XLOOKUP(9,A:A,B:B)'),'2:26':formula('=MAXIFS(B:B,A:A,">0")')});
  const calculator=new WorkbookCalculator(),first=calculator.calculate(doc,{maxSteps:300});
  assert.deepEqual(first.get(doc.sheets[0]!.id,1,26).value,number(90));
  assert.deepEqual(first.get(doc.sheets[0]!.id,2,26).value,number(90));
  assert.ok(first.steps<300);
  const session=new DocumentSession(doc),sheetId=doc.sheets[0]!.id;
  session.execute(setCells(session.snapshot(),sheetId,[{row:1048576,column:2,cell:{value:number(91)}}]));
  const next=session.snapshot().document;assert.equal(next.kind,'sheets');
  const changed=calculator.calculate(next,{maxSteps:300});
  assert.equal(changed.computedCells,2);assert.deepEqual(changed.get(sheetId,1,26).value,number(91));
  session.undo();const prior=session.snapshot().document;assert.equal(prior.kind,'sheets');
  assert.deepEqual(calculator.calculate(prior).get(sheetId,2,26).value,number(90));
  const token=new CancellationToken();token.cancel();
  assert.throws(()=>new WorkbookCalculator().calculate(doc,{cancellation:token}),e=>e instanceof OfficeError&&e.code==='cancelled');
  assert.throws(()=>new WorkbookCalculator().calculate(doc,{maxSteps:10}),e=>e instanceof OfficeError&&e.code==='limit');
});

test('M31 known SpreadsheetML future prefixes normalize without stripping unknown names or string literals',()=>{
  for(const name of FUTURE_FUNCTIONS){
    assert.equal(canonicalFunctionName('_xlfn.'+name),name);
    assert.ok(formulaIsSupported(parseFormula('=_xlfn.'+name+'(A1)')));
  }
  assert.equal(canonicalFunctionName('_xlfn.FUTUREFUNCTION'),'_XLFN.FUTUREFUNCTION');
  assert.equal(formulaIsSupported(parseFormula('=_xlfn.FUTUREFUNCTION(A1)')),false);
  expected('=_xlfn.IFNA(#N/A,"missing")',text('missing'));
  assert.equal(serializeFormula(parseFormula('=_xlfn.IFNA("_xlfn.XLOOKUP",42)')),'=IFNA("_xlfn.XLOOKUP",42)');
});
