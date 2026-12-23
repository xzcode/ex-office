// SPDX-License-Identifier: MIT
// M37: documented scalar/range profiles; numerical examples use independent identities.
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {OfficeError} from '@office-ex/contracts';
import {WorkbookCalculator,formulaToXlsx,formulaFromXlsx,formulaFunctionInfo,isLegacyFormulaFunction,parseFormula} from '@office-ex/sheets';
import {M37_FUNCTIONS} from '../packages/sheets/src/m37-catalog.js';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {validateCatalogs,availableLocales,message} from '@office-ex/i18n';

const f=(source:string)=>({value:{kind:'formula' as const,source}});
const n=(value:number)=>({value:{kind:'number' as const,value}});
const t=(value:string)=>({value:{kind:'string' as const,value}});
type Input=Record<string,{value:CellValue}>;
const fixture:Input={'1:1':n(1),'2:1':n(2),'3:1':n(3),'4:1':n(4),'5:1':n(5),'1:2':n(2),'2:2':n(4),'3:2':n(6),'4:2':n(8),'5:2':n(10)};
function run(source:string,cells:Input=fixture,system:'1900'|'1904'='1900'){
 const doc=createDocument('sheets','m37-functions');doc.dateSystem=system;
 const s=doc.sheets[0]!;Object.assign(s.cells,cells,{'20:20':f(source)});
 return new WorkbookCalculator().calculate(doc).get(s.id,20,20);
}
const cases:readonly [string,number|string][]=[
 ['PI()',Math.PI],['EXP(1)',Math.E],['LN(EXP(2))',2],['LOG10(1000)',3],['LOG(81,3)',4],
 ['SIN(PI()/6)',0.5],['COS(PI()/3)',0.5],['TAN(PI()/4)',1],['ASIN(0.5)',Math.PI/6],['ACOS(0.5)',Math.PI/3],['ATAN(1)',Math.PI/4],['ATAN2(-1,1)',3*Math.PI/4],
 ['SINH(1)',(Math.E-1/Math.E)/2],['COSH(1)',(Math.E+1/Math.E)/2],['TANH(1)',(Math.E**2-1)/(Math.E**2+1)],
 ['DEGREES(PI())',180],['RADIANS(90)',Math.PI/2],['FACT(5)',120],['COMBIN(10,3)',120],['QUOTIENT(-17,5)',-3],['GCD(24,36,48)',12],['LCM(4,6,10)',60],['SUMSQ(A1:A5)',55],
 ['PMT(0.1,2,100)',-121/2.1],['PV(0.1,2,0,-121)',100],['FV(0.1,2,,-100)',121],['NPER(0.1,0,100,-121)',2],
 ['IPMT(0.1,1,2,100)',-10],['PPMT(0.1,1,2,100)',-121/2.1+10],
 ['SLN(1000,100,5)',180],['SYD(1000,100,5,1)',300],['EFFECT(0.12,12)',1.01**12-1],['NOMINAL(0.21,2)',0.2],
 ['NPV(0.1,110,121)',200],['IRR({-100;0;121},0.2)',0.1],
 ['DEC2BIN(10,5)','01010'],['DEC2OCT(10,4)','0012'],['DEC2HEX(10,4)','000A'],
 ['BIN2DEC("1010")',10],['BIN2OCT("1010",4)','0012'],['BIN2HEX("1010",4)','000A'],
 ['OCT2DEC("12")',10],['OCT2BIN("12",5)','01010'],['OCT2HEX("12",4)','000A'],
 ['HEX2DEC("A")',10],['HEX2BIN("A",5)','01010'],['HEX2OCT("A",4)','0012'],
 ['BITAND(1099511627777,1099511627776)',1099511627776],['BITOR(1099511627776,3)',1099511627779],['BITXOR(1099511627779,3)',1099511627776],
 ['BITLSHIFT(3,40)',3*2**40],['BITRSHIFT(3*2^40,40)',3],
 ['AVEDEV(A1:A5)',1.2],['DEVSQ(A1:A5)',10],
 ['PERCENTILE(A1:A5,0.25)',2],['PERCENTILE.INC(A1:A5,0.375)',2.5],['PERCENTILE.EXC(A1:A5,0.25)',1.5],
 ['QUARTILE(A1:A5,3)',4],['QUARTILE.INC(A1:A5,1)',2],['QUARTILE.EXC(A1:A5,3)',4.5],
 ['RANK(2,A1:A5)',4],['RANK.EQ(2,A1:A5,1)',2],['RANK.AVG(3,{1;3;3;4})',2.5],
 ['CORREL(A1:A5,B1:B5)',1],['PEARSON(A1:A5,B1:B5)',1],['COVAR(A1:A5,B1:B5)',4],['COVARIANCE.P(A1:A5,B1:B5)',4],['COVARIANCE.S(A1:A5,B1:B5)',5],
 ['RSQ(A1:A5,B1:B5)',1],['SLOPE(B1:B5,A1:A5)',2],['INTERCEPT(B1:B5,A1:A5)',0],['FORECAST(6,B1:B5,A1:A5)',12],['FORECAST.LINEAR(7,B1:B5,A1:A5)',14],
 ['WEEKNUM(DATE(2024,1,7),2)',1],['ISOWEEKNUM(DATE(2021,1,1))',53],
 ['NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,7))',5],['WORKDAY(DATE(2024,1,5),1)',45299],
];
function close(actual:number,expected:number,source:string){assert.ok(Math.abs(actual-expected)<=1e-10*Math.max(1,Math.abs(expected)),source+': '+actual+' != '+expected);}
for(const [source,expected] of cases)test('M37 '+source,()=>{
 const result=run('='+source);assert.equal(result.state,'valid',source+': '+JSON.stringify(result));
 if(typeof expected==='number'){assert.equal(result.value?.kind,'number');close(result.value.value,expected,source);}
 else assert.deepEqual(result.value,{kind:'string',value:expected});
});
test('M37 every new function has an executed numerical/string regression and discoverable metadata',()=>{
 const tested=new Set(cases.map(([source])=>source.split('(')[0]));
 assert.deepEqual([...tested].sort(),M37_FUNCTIONS.map(f=>f.name).sort());
 for(const f of M37_FUNCTIONS)assert.equal(formulaFunctionInfo(f.name)?.example,f.example);
 validateCatalogs();assert.equal(availableLocales().length,22);
 for(const locale of availableLocales())for(const key of ['formulaCategoryFinancial','formulaCategoryEngineering'] as const)assert.ok(message(locale,key).trim());
});
test('M37 invalid domain and arity are typed Excel-style errors, unsupported cases stay uncomputed',()=>{
 for(const [source,expected] of [
  ['PI(1)','#VALUE!'],['LOG(-1)','#NUM!'],['LN(0)','#NUM!'],['LOG(10,1)','#DIV/0!'],['ATAN2(0,0)','#DIV/0!'],['ASIN(2)','#NUM!'],['FACT(171)','#NUM!'],['COMBIN(2,3)','#NUM!'],['QUOTIENT(1,0)','#DIV/0!'],
  ['DEC2BIN(512)','#NUM!'],['DEC2HEX(255,1)','#NUM!'],['HEX2DEC("G")','#NUM!'],['BIN2OCT("2")','#NUM!'],['BITLSHIFT(2^47,1)','#NUM!'],['BITAND(-1,1)','#NUM!'],['BITRSHIFT(1,54)','#NUM!'],
  ['EFFECT(-1,12)','#NUM!'],['IPMT(0.1,0,2,100)','#NUM!'],['SLN(100,0,0)','#DIV/0!'],['IRR({1;2;3})','#NUM!'],['NPV(-1,1)','#DIV/0!'],
  ['PERCENTILE.EXC({1;2},0.1)','#NUM!'],['RANK(7,{1;2})','#N/A'],['CORREL({1;2},{1;2;3})','#N/A'],['CORREL({1;1},{2;3})','#DIV/0!'],['WEEKNUM(DATE(2024,1,1),3)','#NUM!'],
  ['GCD(4,-1)','#NUM!'],['SUMSQ({1;#N/A})','#N/A'],
 ] as const)assert.deepEqual(run('='+source).value,{kind:'error',value:expected},source);
 assert.equal(run('=IRR({-100;200;-90})').state,'unsupported');
 assert.equal(run('=WEEKNUM("1/1/2024")').state,'unsupported');
 assert.equal(run('=WORKDAY(60,1)').state,'unsupported');
});
test('M37 engineering signed two-complement conversions and 48-bit shifts',()=>{
 for(const [source,expected] of [['DEC2BIN(-1)','1111111111'],['DEC2OCT(-1)','7777777777'],['DEC2HEX(-1)','FFFFFFFFFF'],['BIN2DEC("1000000000")',-512],['OCT2DEC("4000000000")',-(2**29)],['HEX2DEC("8000000000")',-(2**39)],['HEX2BIN("FFFFFFFFFF")','1111111111'],['BIN2HEX("1111111111")','FFFFFFFFFF'],['BITLSHIFT(16,-2)',4],['BITRSHIFT(4,-2)',16]] as const){
  const value=run('='+source).value;assert.deepEqual(value,{kind:typeof expected==='string'?'string':'number',value:expected},source);
 }
});
test('M37 sparse ranges, reference coercion, stable paired statistics and payment timing',()=>{
 const cells:Input={'1:1':n(1),'3:1':t('text'),'1048576:1':n(3)};
 assert.deepEqual(run('=SUMSQ(A:A)',cells).value,{kind:'number',value:10});
 assert.deepEqual(run('=PERCENTILE.INC(A:A,0.5)',cells).value,{kind:'number',value:2});
 assert.deepEqual(run('=GCD(A:A)',cells).value,{kind:'number',value:1});
 const data={'1:1':n(1e12+1),'2:1':n(1e12+2),'3:1':n(1e12+3),'1:2':n(2),'2:2':n(4),'3:2':n(6)};
 assert.deepEqual(run('=SLOPE(B1:B3,A1:A3)',data).value,{kind:'number',value:2});
 assert.deepEqual(run('=IPMT(0.1,1,3,100,0,1)').value,{kind:'number',value:0});
 const pmt=run('=PMT(0.1,3,100,0,1)').value,ipmt=run('=IPMT(0.1,2,3,100,0,1)').value,ppmt=run('=PPMT(0.1,2,3,100,0,1)').value;
 assert.equal(pmt?.kind,'number');assert.equal(ipmt?.kind,'number');assert.equal(ppmt?.kind,'number');close(ipmt.value+ppmt.value,pmt.value,'payment split');
 assert.deepEqual(run('=PMT(0,4,100)').value,{kind:'number',value:-25});
});
test('M37 working dates, duplicate holidays, reversed spans and 1904 serial system',()=>{
 for(const [source,expected] of [['NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,7),{45292;45292;45293;45297})',3],['NETWORKDAYS(DATE(2024,1,7),DATE(2024,1,1))',-5],['WORKDAY(DATE(2024,1,5),1,DATE(2024,1,8))',45300],['WORKDAY(DATE(2024,1,8),-1)',45296],['WORKDAY(DATE(2024,1,6),0)',45297]] as const)assert.deepEqual(run('='+source).value,{kind:'number',value:expected},source);
 assert.deepEqual(run('=WORKDAY(DATE(2024,1,5),1)',{},'1904').value,{kind:'number',value:45299-1462});
 assert.deepEqual(run('=ISOWEEKNUM(DATE(2021,1,1))',{},'1904').value,{kind:'number',value:53});
});
test('M37 vectorized scalar calls, range consumption, cancellation and error propagation',()=>{
 const a=run('=FACT(SEQUENCE(3))').array;assert.ok(a);assert.deepEqual(a.values.map(v=>v.kind==='number'?v.value:v.kind),[1,2,6]);
 assert.deepEqual(run('=SUM(FACT(SEQUENCE(3)))').value,{kind:'number',value:9});
 assert.deepEqual(run('=PMT(#REF!,2,100)').value,{kind:'error',value:'#REF!'});
 const doc=createDocument('sheets','m37-budget');doc.sheets[0]!.cells['1:1']=f('=COMBIN(10000,5000)');
 assert.throws(()=>new WorkbookCalculator().calculate(doc,{maxSteps:10}),e=>e instanceof OfficeError&&e.code==='limit');
});
test('M37 normal XLSX and native BIFF8 built-ins preserve formula and scalar caches',()=>{
 const doc=createDocument('sheets','m37-native'),s=doc.sheets[0]!;
 Object.assign(s.cells,fixture,{'1:4':f('=PI()'),'2:4':f('=PMT(0,4,100)'),'3:4':f('=NPV(0,A1:A5)'),'4:4':f('=CORREL(A1:A5,B1:B5)'),'5:4':f('=PERCENTILE(A1:A5,0.25)'),'6:4':f('=IRR(A1:A5)')});
 const old=writeLegacyXls(doc),reopened=openLegacyXls(old,doc.documentId);
 for(const [key,expected]of [['1:4',Math.PI],['2:4',-25],['3:4',15],['4:4',1],['5:4',2]] as const){
  const v=new Map(reopened.cachedValues).get('sheet-1!'+key);assert.equal(v?.kind,'number');close(v.value,expected,key);
 }
 assert.deepEqual(new Map(reopened.cachedValues).get('sheet-1!6:4'),{kind:'error',value:'#NUM!'});
 assert.deepEqual(reopened.document.sheets[0]!.cells['1:4']?.value,s.cells['1:4']?.value);
 s.cells['7:4']=f('=BITOR(4,1)');s.cells['8:4']=f('=RANK.AVG(3,A1:A5)');s.cells['9:4']=f('=DEC2BIN(10,5)');
 const bytes=writeSheetsXlsx(doc),xml=new TextDecoder().decode(openOpc(bytes).parts.get('xl/worksheets/sheet1.xml'));
 assert.match(xml,/_xlfn.BITOR/);assert.match(xml,/_xlfn.RANK.AVG/);assert.doesNotMatch(xml,/<f t="array"/);
 const after=openSheetsXlsx(bytes,doc.documentId),cache=new Map(after.cachedValues);
 assert.deepEqual(cache.get('sheet-1!9:4'),{kind:'string',value:'01010'});
 assert.deepEqual(saveSheetsXlsx(bytes,after.document),bytes);
 assert.equal(formulaFromXlsx(formulaToXlsx('=FORECAST.LINEAR(6,B1:B5,A1:A5)')),'=FORECAST.LINEAR(6,B1:B5,A1:A5)');
 assert.throws(()=>writeLegacyXls(doc),{code:'unsupported'});
});

test('M37 all 77 functions can roundtrip their tested profiles through native XLSX and the admitted BIFF8 subset',()=>{
 const doc=createDocument('sheets','m37-all-native'),s=doc.sheets[0]!;
 Object.assign(s.cells,fixture);
 for(const [index,[source]]of cases.entries())s.cells[(index+1)+':4']=f('='+source);
 const result=openSheetsXlsx(writeSheetsXlsx(doc),doc.documentId),cache=new Map(result.cachedValues);
 for(const [index,[source,expected]]of cases.entries()){
  const key=(index+1)+':4',v=cache.get('sheet-1!'+key);
  assert.deepEqual(result.document.sheets[0]!.cells[key]?.value,f('='+source).value,source);
  if(typeof expected==='number'){assert.equal(v?.kind,'number',source);close(v.value,expected,source);}
  else assert.deepEqual(v,{kind:'string',value:expected},source);
 }
 const legacy=createDocument('sheets','m37-all-biff8'),ls=legacy.sheets[0]!;
 Object.assign(ls.cells,fixture,{'1:3':n(-100),'2:3':n(0),'3:3':n(121)});
 let i=0;const checks:{key:string;expected:number|string;source:string}[]=[];
 for(const [source,expected]of cases){
  const name=source.split('(')[0]!;if(!isLegacyFormulaFunction(name))continue;
  const safe=name==='IRR'?'IRR(C1:C3,0.2)':source,key=(++i)+':4';
  ls.cells[key]=f('='+safe);checks.push({key,expected,source:safe});
 }
 const old=openLegacyXls(writeLegacyXls(legacy),legacy.documentId),oldCache=new Map(old.cachedValues);
 assert.equal(checks.length,42);
 for(const {key,expected,source}of checks){
  const v=oldCache.get('sheet-1!'+key);assert.equal(v?.kind,'number',source);close(v.value,Number(expected),source);
  const stored=old.document.sheets[0]!.cells[key]?.value;assert.equal(stored?.kind,'formula',source);assert.deepEqual(parseFormula(stored.source),parseFormula('='+source),source);
 }
});
