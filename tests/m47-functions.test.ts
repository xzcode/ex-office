// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,formulaToXlsx,formulaFromXlsx,formulaFunctionInfo,availableFormulaFunctions,isLegacyFormulaFunction,BIFF8_FUNCTION_IDS,functionArgumentFields} from '@office-ex/sheets';
import {M47_FUNCTIONS} from '../packages/sheets/src/m47-catalog.js';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {validateCatalogs,availableLocales,message} from '@office-ex/i18n';
const cases:readonly [string,number|string][]=[
 ['ACOSH(2)',1.3169578969248166],['ASINH(1)',0.881373587019543],['ATANH(0.5)',0.5493061443340548],
 ['COT(PI()/4)',1],['ACOT(-1)',3*Math.PI/4],['COTH(1)',1.3130352854993312],['ACOTH(2)',0.5493061443340548],
 ['SEC(0)',1],['CSC(PI()/2)',1],['SECH(0)',1],['CSCH(1)',0.8509181282393216],['SQRTPI(4)',2*Math.sqrt(Math.PI)],
 ['FACTDOUBLE(7)',105],['COMBINA(4,3)',20],['MROUND(7,2)',8],['CEILING(-7,2)',-6],['FLOOR(-7,2)',-8],
 ['CEILING.MATH(-7,2,1)',-8],['FLOOR.MATH(-7,2,1)',-6],['CEILING.PRECISE(-7,-2)',-6],['FLOOR.PRECISE(-7,-2)',-8],['ISO.CEILING(-7,2)',-6],['EVEN(-3)',-4],['ODD(-4)',-5],
 ['CHAR(65)','A'],['CODE("ABC")',65],['CLEAN("a"&CHAR(9)&"b")','ab'],['PROPER("hello WORLD 2nd")','Hello World 2Nd'],['UNICHAR(20013)','中'],['UNICODE("中")',20013],
 ['CONCAT({"A","B";"C","D"})','ABCD'],['TEXTJOIN(",",FALSE,A6:A8)','a,,c'],
 ['GEOMEAN({1;4;16})',4],['HARMEAN({1;2;4})',12/7],['SKEW({1;2;3;4})',0],['SKEW.P({1;2;3;4})',0],['KURT({1;2;3;4})',-1.2],
 ['MODE({1;2;2;3})',2],['MODE.SNGL({1;2;2;3})',2],['STANDARDIZE(10,8,2)',1],
 ['NORMDIST(1,0,1,TRUE)',0.8413447460685429],['NORMSDIST(-3)',0.0013498980316300946],['NORMINV(0.5,10,2)',10],['NORMSINV(0.025)',-1.959963984540054],
 ['NORM.DIST(0,0,1,FALSE)',0.3989422804014327],['NORM.S.DIST(0,FALSE)',0.3989422804014327],['NORM.INV(0.5,10,2)',10],['NORM.S.INV(0.975)',1.959963984540054],
 ['DELTA(3,3)',1],['GESTEP(3,2)',1],['ERF(1)',0.8427007929497149],['ERFC(1)',0.15729920705028513],['ERF.PRECISE(1)',0.8427007929497149],['ERFC.PRECISE(1)',0.15729920705028513],
 ['DB(1000,100,5,1)',369],['DDB(1000,100,5,1)',400],['RRI(2,100,121)',0.1],['PDURATION(0.1,100,121)',2],['ISPMT(0.1,0,5,100)',-10],['RATE(2,0,100,-121)',0.1],
 ['FVSCHEDULE(100,{0.1;0.2})',132],['MIRR({-100;0;121},0.1,0.1)',0.1],['XNPV(0.1,J1:J3,K1:K3)',0],['XIRR(J1:J3,K1:K3)',0.1],
 ['DAYS360(DATE(2024,1,1),DATE(2024,2,1))',30],['NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,7),11)',6],['WORKDAY.INTL(DATE(2024,1,5),1,11)',45297],
 ['DSUM(A1:C5,"Amount",E1:F3)',90],['DCOUNT(A1:C5,"Amount",E1:F3)',3],['DCOUNTA(A1:C5,"Amount",E1:F3)',3],
 ['DAVERAGE(A1:C5,"Amount",E1:F3)',30],['DMIN(A1:C5,"Amount",E1:F3)',20],['DMAX(A1:C5,"Amount",E1:F3)',40],
 ['DPRODUCT(A1:C5,"Amount",E1:F3)',24000],['DGET(A1:C5,"Amount",H1:H2)',20],
 ['DSTDEV(A1:C5,"Amount",E1:F3)',10],['DSTDEVP(A1:C5,"Amount",E1:F3)',Math.sqrt(200/3)],['DVAR(A1:C5,"Amount",E1:F3)',100],['DVARP(A1:C5,"Amount",E1:F3)',200/3]
];
const value=(v:number|string):CellValue=>typeof v==='number'?{kind:'number',value:v}:{kind:'string',value:v};
function fixture(system:'1900'|'1904'='1900'){
 const d=createDocument('sheets','m47-functions');d.dateSystem=system;const s=d.sheets[0]!;
 const put=(r:number,c:number,v:number|string)=>{s.cells[r+':'+c]={value:value(v)};};
 const rows=[['Region','Product','Amount'],['East','A',10],['West','A',20],['East','B',30],['East','C',40]];
 rows.forEach((row,i)=>row.forEach((v,j)=>put(i+1,j+1,v)));put(1,5,'Region');put(1,6,'Amount');put(2,5,'East');put(2,6,'>=30');put(3,5,'West');put(1,8,'Region');put(2,8,'West');
 put(6,1,'a');put(8,1,'c');[-100,0,121].forEach((v,i)=>put(i+1,10,v));[44197,44562,44927].forEach((v,i)=>put(i+1,11,v-(system==='1904'?1462:0)));
 return d;
}
function run(source:string,system:'1900'|'1904'='1900'){const d=fixture(system),s=d.sheets[0]!;s.cells['20:20']={value:{kind:'formula',source}};return new WorkbookCalculator().calculate(d).get(s.id,20,20);}
function expect(v:ReturnType<typeof run>,expected:number|string,source:string){assert.equal(v.state,'valid',source+' '+JSON.stringify(v));if(typeof expected==='number'){assert.equal(v.value?.kind,'number');assert.ok(Math.abs(v.value.value-expected)<=1e-9*Math.max(1,Math.abs(expected)),source+' '+v.value.value+' != '+expected);}else assert.deepEqual(v.value,{kind:'string',value:expected});}
for(const [source,expected]of cases)test('M47 '+source,()=>expect(run('='+source),expected,source));
test('M47 every registered function has a real result case, metadata, native future mapping and picker',()=>{
 assert.deepEqual(M47_FUNCTIONS.map(f=>f.name).sort(),cases.map(([f])=>f.split('(')[0]).sort());
 assert.equal(availableFormulaFunctions().length,278);
 for(const f of M47_FUNCTIONS){assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
 assert.deepEqual(functionArgumentFields('TEXTJOIN',3).map(f=>f.name),['delimiter','ignore_empty','text1']);assert.equal(functionArgumentFields('DCOUNT',3)[1]!.required,false);
 validateCatalogs();for(const locale of availableLocales())assert.ok(message(locale,'formulaCategoryDatabase'));
});
test('M47 domain errors and unsupported profiles remain typed',()=>{
 for(const [source,error]of [['FACTDOUBLE(-1)','#NUM!'],['NORM.S.INV(1)','#NUM!'],['NORM.DIST(1,0,0,TRUE)','#NUM!'],['CHAR(0)','#VALUE!'],['DGET(A1:C5,"Amount",E1:F3)','#NUM!'],['MIRR({1;2},0.1,0.1)','#DIV/0!'],['COT(0)','#DIV/0!'],['NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,7),"foo")','#VALUE!']]){
 const result=run('='+source);assert.equal(result.state,'error',source);assert.deepEqual(result.value,{kind:'error',value:error},source);}
 assert.equal(run('=CHAR(233)').state,'unsupported');assert.equal(run('=CODE("é")').state,'unsupported');assert.equal(run('=RATE(2,50,100,-200)').state,'unsupported');
 expect(run('=DCOUNT(A1:C5,,E1:F3)'),3,'optional field');
 expect(run('=DCOUNTA(A1:C5,,E1:F3)'),3,'optional field');
 expect(run('=WORKDAY.INTL(DATE(2024,1,5),1,"0000011")', '1904'),45299-1462,'1904');
 expect(run('=NETWORKDAYS.INTL(DATE(2024,1,7),DATE(2024,1,1),1)'),-5,'reversed');
 expect(run('=XIRR(J1:J3,K1:K3)', '1904'),0.1,'1904 cashflows');
 expect(run('=TEXTJOIN(",",TRUE,A6:A8)'),'a,c','ignore blanks');
});
test('M47 sparse aggregations, database formula criteria guard, native all-name XLSX roundtrip',()=>{
 const d=fixture();const sh=d.sheets[0]!;cases.forEach(([source],i)=>{sh.cells[(i+1)+':20']={value:{kind:'formula',source:'='+source}};});
 const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId);
 assert.deepEqual(opened.document.sheets[0]!.cells,sh.cells);
 const cache=new Map(opened.cachedValues);for(const [i,[source,expected]]of cases.entries()){const v=cache.get('sheet-1!'+(i+1)+':20');assert.ok(v,source);expect({state:'valid',value:v},expected,source);}
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 const db=fixture();db.sheets[0]!.cells['2:5']={value:{kind:'formula',source:'="East"'}};db.sheets[0]!.cells['20:20']={value:{kind:'formula',source:'=DSUM(A1:C5,"Amount",E1:F3)'}};assert.equal(new WorkbookCalculator().calculate(db).get('sheet-1',20,20).state,'unsupported');
});
test('M47 new BIFF8 built-in subset roundtrips actual native reference and scalar operands',()=>{
 const d=fixture(),s=d.sheets[0]!;const subset=cases.filter(([source])=>isLegacyFormulaFunction(source.split('(')[0]!)).map(([source,expected])=>[source,expected] as [string,number|string]);
 // Replace array constants with cell references (legacy array-constant
 // profile intentionally not admitted), without changing result contracts.
 const extra=[['GEOMEAN(L1:L3)',4],['HARMEAN(M1:M3)',12/7],['SKEW(N1:N4)',0],['KURT(N1:N4)',-1.2],['MODE(O1:O4)',2],['MIRR(J1:J3,0.1,0.1)',0.1]] as const;
 for(const [i,v]of [1,4,16].entries())s.cells[(i+1)+':12']={value:value(v)};
 for(const [i,v]of [1,2,4].entries())s.cells[(i+1)+':13']={value:value(v)};
 for(const [i,v]of [1,2,3,4].entries())s.cells[(i+1)+':14']={value:value(v)};
 for(const [i,v]of [1,2,2,3].entries())s.cells[(i+1)+':15']={value:value(v)};
 const legacy=[...subset.filter(([source])=>!source.includes('{')),...extra];
 assert.equal(new Set(legacy.map(([f])=>f.split('(')[0])).size,M47_FUNCTIONS.filter(f=>isLegacyFormulaFunction(f.name)).length);
 for(const [i,[source]]of legacy.entries())s.cells[(i+1)+':20']={value:{kind:'formula',source:'='+source}};
 const old=openLegacyXls(writeLegacyXls(d),d.documentId),cache=new Map(old.cachedValues);
 for(const [i,[source,expected]]of legacy.entries()){assert.equal(old.document.sheets[0]!.cells[(i+1)+':20']!.value.kind,'formula');const v=cache.get('sheet-1!'+(i+1)+':20');assert.ok(v,source);expect({state:'valid',value:v},expected,source);}
});
