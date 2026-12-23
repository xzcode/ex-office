// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {formulaToXlsx,formulaFromXlsx,parseFormula,serializeFormula,WorkbookCalculator,createCalculationUpdate,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate,isLegacyFormulaFunction,type WorkerCalculationUpdate} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls,saveLegacyXls} from '@office-ex/format-service';
import {readCfb,writeCfb} from '@office-ex/cfb';
import {readFileSync} from 'node:fs';

const formula=(source:string)=>({value:{kind:'formula' as const,source}});
const number=(value:number)=>({value:{kind:'number' as const,value}});
function workbookData(bytes:Uint8Array):Uint8Array{
 const stream=readCfb(bytes).entries.find(e=>e.type==='stream'&&e.path[0]==='Workbook');assert.ok(stream&&stream.type==='stream');return stream.data;
}
function nativeFormulas(data:Uint8Array):{offset:number;tokens:number[]}[]{
 const records:{offset:number;tokens:number[]}[]=[],view=new DataView(data.buffer,data.byteOffset,data.byteLength);
 for(let offset=0;offset<data.length;){const type=view.getUint16(offset,true),length=view.getUint16(offset+2,true);if(type===6)records.push({offset:offset+4,tokens:[...data.subarray(offset+26,offset+4+length)]});offset+=4+length;}
 return records;
}

test('M31 future-function names are exchanged only in call tokens',()=>{
 const source=`=IFNA(XLOOKUP(A1,'O''Brien XLOOKUP('!A1:A3,B1:B3),"IFNA(""_xlfn.XLOOKUP("")")`;
 const native=`=_xlfn.IFNA(_xlfn.XLOOKUP(A1,'O''Brien XLOOKUP('!A1:A3,B1:B3),"IFNA(""_xlfn.XLOOKUP("")")`;
 assert.equal(formulaToXlsx(source),native);
 assert.equal(formulaToXlsx(native),native);
 assert.equal(formulaFromXlsx(native),source);
 // M33 distinguishes explicitly prefixed built-ins from local LAMBDA bindings.
 const nativeAst=parseFormula(native),sourceAst=parseFormula(source);
 assert.equal(nativeAst.kind,'call');assert.equal(nativeAst.explicitBuiltin,true);
 assert.equal(nativeAst.args[0]?.kind,'call');assert.equal(nativeAst.args[0].explicitBuiltin,true);
 assert.deepEqual(parseFormula(formulaFromXlsx(native)),sourceAst);
 assert.equal(serializeFormula(nativeAst),serializeFormula(sourceAst));
 assert.equal(formulaToXlsx('=_xlfn.FUTUREFUNCTION(A1)+IFNA!A1'),'=_xlfn.FUTUREFUNCTION(A1)+IFNA!A1');
 assert.equal(formulaFromXlsx('=_xlfn.FUTUREFUNCTION("_xlfn.IFNA(")'),'=_xlfn.FUTUREFUNCTION("_xlfn.IFNA(")');
});

test('M31 XLSX native formula prefixes, exact source retention and recalculated saves',()=>{
 const doc=createDocument('sheets','native-new-formulas'),sheet=doc.sheets[0]!;
 for(const [row,n]of [10,20,30].entries()){sheet.cells[(row+1)+':1']=number(n);sheet.cells[(row+1)+':2']=number(n*10);}
 sheet.cells['1:4']=formula('=IFNA(XLOOKUP(20,A1:A3,B1:B3),-1)');
 sheet.cells['2:4']=formula('=STDEV.S(A1:A3)');
 const bytes=writeSheetsXlsx(doc),xml=new TextDecoder().decode(openOpc(bytes).parts.get('xl/worksheets/sheet1.xml'));
 assert.ok(xml.includes('_xlfn.IFNA(_xlfn.XLOOKUP('));assert.ok(xml.includes('_xlfn.STDEV.S('));
 const reopened=openSheetsXlsx(bytes,doc.documentId,doc.title);
 assert.deepEqual(reopened.document.sheets[0]!.cells['1:4']!.value,sheet.cells['1:4']!.value);
 assert.deepEqual(reopened.cachedValues.find(([k])=>k==='sheet-1!1:4')?.[1],{kind:'number',value:200});
 assert.deepEqual(saveSheetsXlsx(bytes,reopened.document),bytes);
 reopened.document.sheets[0]!.cells['2:2']=number(250);
 const edited=saveSheetsXlsx(bytes,reopened.document),after=openSheetsXlsx(edited,doc.documentId,doc.title);
 assert.deepEqual(after.cachedValues.find(([k])=>k==='sheet-1!1:4')?.[1],{kind:'number',value:250});
 assert.deepEqual(after.document.sheets[0]!.cells['1:4']!.value,sheet.cells['1:4']!.value);
 assert.throws(()=>writeLegacyXls(doc),{code:'unsupported'});
});

test('M31 native XLS fixed/variable calls and new legacy functions roundtrip',()=>{
 const doc=createDocument('sheets','biff-formulas'),sheet=doc.sheets[0]!;
 const cases:readonly [string,CellValue][]=[
  ['=LEN("hello")',{kind:'number',value:5}],
  ['=SUM(1,2,3)',{kind:'number',value:6}],
  ['=ROUND(-1.475,2)',{kind:'number',value:-1.48}],
  ['=ISNONTEXT(42)',{kind:'boolean',value:true}],
  ['=CHOOSE(2,10,20)',{kind:'number',value:20}],
  ['=ERROR.TYPE(#REF!)',{kind:'number',value:4}],
  ['=TRUE()',{kind:'boolean',value:true}],
  ['=NA()',{kind:'error',value:'#N/A'}]
 ];
 for(const [i,[source]]of cases.entries())sheet.cells[(i+1)+':1']=formula(source);
 const bytes=writeLegacyXls(doc),source=openLegacyXls(bytes,doc.documentId,doc.title);
 assert.deepEqual(saveLegacyXls(bytes,source.document),bytes);
 for(const [i,[,expected]]of cases.entries())assert.deepEqual(source.cachedValues.find(([k])=>k===`sheet-1!${i+1}:1`)?.[1],expected);
 // Inspect the native FORMULA RPN, not just our own AST reader.
 const tails=nativeFormulas(workbookData(bytes)).map(r=>r.tokens);
 assert.deepEqual(tails[0]!.slice(-3),[0x41,32,0]); // LEN has fixed arity.
 assert.deepEqual(tails[1]!.slice(-4),[0x42,3,4,0]); // SUM has variable arity.
 assert.deepEqual(tails[6],[0x41,34,0]);
 assert.equal(isLegacyFormulaFunction('DATE'),true);assert.equal(isLegacyFormulaFunction('XLOOKUP'),false);
});

test('M31 XLS native arguments preserve reference, value and array classes',()=>{
 const doc=createDocument('sheets','native-argument-classes'),sheet=doc.sheets[0]!;
 const data={id:'sheet-2',name:'Data',rows:{},columns:{},cells:{'1:1':number(1),'2:1':number(2),'1:2':number(10),'2:2':number(20)},merges:[]};doc.sheets.push(data);
 Object.assign(sheet.cells,data.cells);
 const cases:readonly [string,number,readonly (readonly [number,number])[]][]=[
  ['=COUNTIF(A1,1)',1,[[0,0x24]]],
  ['=COUNTBLANK(A3)',1,[[0,0x24]]],
  ['=SUMIF(A1,1,B1)',10,[[0,0x24],[8,0x24]]],
  ['=COUNTIF(Data!A1,1)',1,[[0,0x3a]]],
  ['=SUMIF(Data!A1,1,Data!B1)',10,[[0,0x3a],[10,0x3a]]],
  ['=SUMPRODUCT(A1:A2,B1:B2)',50,[[0,0x65],[9,0x65]]],
  ['=SUMPRODUCT(Data!A1:A2,Data!B1:B2)',50,[[0,0x7b],[11,0x7b]]],
  ['=SUMPRODUCT(A1,B1)',10,[[0,0x64],[5,0x64]]],
  ['=SUMPRODUCT(Data!A1,Data!B1)',10,[[0,0x7a],[7,0x7a]]],
  ['=SUM(A1:A2)',3,[[0,0x25]]],
  ['=COUNT(A1)',1,[[0,0x24]]],
  ['=ABS(A1)',1,[[0,0x44]]]
 ];
 for(const [i,[source]]of cases.entries())sheet.cells[(i+1)+':4']=formula(source);
 const bytes=writeLegacyXls(doc),opened=openLegacyXls(bytes,doc.documentId,doc.title),records=nativeFormulas(workbookData(bytes));
 for(const [i,[source,value,markers]]of cases.entries()){
  assert.deepEqual(opened.cachedValues.find(([key])=>key===`sheet-1!${i+1}:4`)?.[1],{kind:'number',value},source);
  for(const [offset,token]of markers)assert.equal(records[i]!.tokens[offset],token,source);
 }
 assert.deepEqual(saveLegacyXls(bytes,opened.document),bytes);
});

test('M31 XLS refuses invalid function arity even in an unselected branch',()=>{
 const doc=createDocument('sheets','native-arity'),sheet=doc.sheets[0]!;
 for(const source of ['=LEFT("abc",1,2)','=RIGHT()','=SUBSTITUTE("a","b")','=FIND("a")','=MATCH(1,A1:A2,0,1)',
  '=INDEX(A1:A2,1,1,1,1)','=SUMIF(A1:A2,1,B1:B2,1)','=IF(TRUE,1,2,3)','=SUM()','=COUNT()',
  '=SUMPRODUCT()','=CHOOSE(1)','=ABS(1,2)','=DATE(2024,1)','=TRUE(1)','=IF(TRUE,42,LEFT("a",1,2))']){
  sheet.cells['1:4']=formula(source);assert.throws(()=>writeLegacyXls(doc),{code:'unsupported'},source);
 }
 sheet.cells['1:4']=formula('=SUM('+Array(30).fill('1').join(',')+')');
 assert.deepEqual(openLegacyXls(writeLegacyXls(doc),doc.documentId).cachedValues[0]![1],{kind:'number',value:30});
 sheet.cells['1:4']=formula('=SUM('+Array(31).fill('1').join(',')+')');assert.throws(()=>writeLegacyXls(doc),{code:'unsupported'});
});

test('M31 XLS checks scalar and reference positions throughout lazy branches',()=>{
 const doc=createDocument('sheets','native-types'),sheet=doc.sheets[0]!;
 for(const expression of ['LEN(A1:A2)','SUM(A1:A2+1)','-A1:A2','A1:A2>0','COUNTIF(1,1)','COUNTBLANK("")',
  'SUMIF(A1:A2,">0",CHOOSE(1,B1:B2,C1:C2))','COUNTIF(IF(TRUE,A1:A2,B1:B2),">0")',
  'SUMPRODUCT(A1:A2*B1:B2)','SUMPRODUCT(1,2)','XLOOKUP(1,A1:A2,B1:B2)','FUTUREFUNCTION(A1)']){
  const source='=IF(TRUE,42,'+expression+')';sheet.cells['1:4']=formula(source);
  assert.throws(()=>writeLegacyXls(doc),{code:'unsupported'},source);
 }
});

test('M31 XLS enforces logical expression size, nesting and operand limits',()=>{
 const doc=createDocument('sheets','native-budgets'),sheet=doc.sheets[0]!;
 const write=(source:string)=>{sheet.cells['1:1']=formula(source);return writeLegacyXls(doc);};
 const text=(last:number)=>'=CONCATENATE('+[255,255,255,last].map(n=>'"'+'x'.repeat(n)+'"').join(',')+')';
 // Rgce counts even compressed strings as 1 + (UTF-16 length + 1) * 2.
 assert.doesNotThrow(()=>write(text(127))); // Exactly 1800 logical bytes.
 assert.throws(()=>write(text(128)),{code:'unsupported'});
 assert.doesNotThrow(()=>write('='+ 'ABS('.repeat(8)+'1'+')'.repeat(8)));
 assert.throws(()=>write('='+ 'ABS('.repeat(9)+'1'+')'.repeat(9)),{code:'unsupported'});
 const nested=(inner:number)=>'=SUM('+[...Array(29).fill('1'),'SUM('+Array(inner).fill('1').join(',')+')'].join(',')+')';
 assert.doesNotThrow(()=>write(nested(11))); // 29 waiting operands plus 11.
 assert.throws(()=>write(nested(12)),{code:'unsupported'});
});

test('M31 both worker transports retain date system and invalidate date-only changes',()=>{
 const doc=createDocument('sheets','worker-dates');doc.dateSystem='1904';
 doc.sheets[0]!.cells['1:1']=formula('=DATE(1904,1,2)');
 const packed=createWorkerCalculationUpdate(undefined,doc,0),full=createCalculationUpdate(undefined,doc,0);
 assert.equal(packed.kind,'packed-full');assert.equal(packed.dateSystem,'1904');
 assert.deepEqual(unpackWorkerCalculationUpdate(packed),full);
 const state=applyCalculationUpdate(undefined,full),calculator=new WorkbookCalculator();
 assert.deepEqual(calculator.calculate(state.document).get('sheet-1',1,1).value,{kind:'number',value:1});
 const changed={...doc,dateSystem:'1900' as const},update=createCalculationUpdate(state,changed,1);
 assert.equal(update.kind,'full');
 const next=applyCalculationUpdate(state,update);
 assert.deepEqual(calculator.calculate(next.document).get('sheet-1',1,1).value,{kind:'number',value:1463});
 const invalid={...packed,dateSystem:'unix'} as unknown as WorkerCalculationUpdate;
 assert.throws(()=>unpackWorkerCalculationUpdate(invalid),{code:'invalid'});
});

test('M31 opens prior dev.9 fixed-as-variable XLS bytes without changing a no-edit save',()=>{
 const bytes=new Uint8Array(readFileSync(new URL('./fixtures/m31-dev9-fixed-as-variable.xls',import.meta.url)));
 const source=openLegacyXls(bytes,'dev9-legacy-token-fixture','Legacy fixed token encoding');
 assert.deepEqual(source.cachedValues.map(([,v])=>v),[{kind:'number',value:-1.48},{kind:'number',value:4}]);
 assert.deepEqual(saveLegacyXls(bytes,source.document),bytes);
 source.document.sheets[0]!.cells['2:1']=formula('=ABS(-6)');
 const changed=saveLegacyXls(bytes,source.document),reopened=openLegacyXls(changed,source.document.documentId,source.document.title);
 assert.deepEqual(reopened.cachedValues.map(([,v])=>v),[{kind:'number',value:-1.48},{kind:'number',value:6}]);
});

test('M31 legacy reconstruction preserves an old encoding rejected by the strict writer',()=>{
 const fixture=new Uint8Array(readFileSync(new URL('./fixtures/m31-dev9-fixed-as-variable.xls',import.meta.url))),data=workbookData(fixture).slice();
 const first=nativeFormulas(data)[0]!;
 // Construct the former encoder's ABS(-1.475,2) representation from ROUND's
 // existing two-argument PtgFuncVar. This is a synthetic preservation case,
 // not a Microsoft Excel interoperability fixture.
 data[first.offset+22+first.tokens.length-2]=24;
 data.set([2,0,15,0,0,0,255,255],first.offset+6); // #VALUE! cache.
 const bytes=writeCfb({entries:[{type:'stream',path:['Workbook'],data}]}),source=openLegacyXls(bytes,'legacy-arity');
 assert.deepEqual(source.cachedValues[0]![1],{kind:'error',value:'#VALUE!'});
 assert.deepEqual(saveLegacyXls(bytes,source.document),bytes);
 assert.throws(()=>writeLegacyXls(source.document),{code:'unsupported'});
});

test('M31 legacy fallback does not discard changed caches, flags or extra streams',()=>{
 const fixture=new Uint8Array(readFileSync(new URL('./fixtures/m31-dev9-fixed-as-variable.xls',import.meta.url))),original=workbookData(fixture);
 for(const change of ['cache','flags','trailing-record','extra-stream']){
  let data=original.slice();const first=nativeFormulas(data)[0]!;
  if(change==='cache')new DataView(data.buffer,data.byteOffset,data.byteLength).setFloat64(first.offset+6,100,true);
  if(change==='flags')data[first.offset+14]=1;
  if(change==='trailing-record'){const more=new Uint8Array(data.length+4);more.set(data);more[data.length]=0xa;data=more;}
  const bytes=writeCfb({entries:[{type:'stream',path:['Workbook'],data},...(change==='extra-stream'?[{type:'stream' as const,path:['Unknown'],data:new Uint8Array([1])}]:[])]});
  assert.throws(()=>openLegacyXls(bytes,'legacy-mutated'),{code:'unsupported'},change);
 }
});

test('M31 date calculations and native date-system records agree for XLS and XLSX',()=>{
 for(const dateSystem of ['1900','1904'] as const){
  const doc=createDocument('sheets','date-native-'+dateSystem);doc.dateSystem=dateSystem;
  doc.sheets[0]!.cells['1:1']=formula('=DATE(1904,1,2)');
  doc.sheets[0]!.cells['2:1']=formula('=YEAR(A1)');
  for(const [write,open]of [[writeLegacyXls,openLegacyXls],[writeSheetsXlsx,openSheetsXlsx]] as const){
   const result=open(write(doc),doc.documentId,doc.title);assert.equal(result.document.dateSystem,dateSystem);
   assert.deepEqual(result.cachedValues.find(([k])=>k==='sheet-1!1:1')?.[1],{kind:'number',value:dateSystem==='1904'?1:1463});
   assert.deepEqual(result.cachedValues.find(([k])=>k==='sheet-1!2:1')?.[1],{kind:'number',value:1904});
  }
 }
});
