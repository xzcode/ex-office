// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,formulaToXlsx,formulaFromXlsx,availableFormulaFunctions,formulaFunctionInfo,isLegacyFormulaFunction,functionArgumentFields,BIFF8_FUNCTION_IDS} from '@office-ex/sheets';
import {M48_FUNCTIONS} from '../packages/sheets/src/m48-catalog.js';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';
type Expected=number|string|boolean;
const cases:readonly [string,Expected][]=[
 ['ROW(A5)',5],['COLUMN(C1)',3],['ROWS(A1:B5)',5],['COLUMNS(A1:B5)',2],['AREAS(A1:B5)',1],
 ['ISREF(A1)',true],['ISFORMULA(H1)',true],['SHEET()',1],['SHEETS()',2],['ADDRESS(2,3)','$C$2'],
 ['DATEVALUE("2024-01-01")',45292],['TIMEVALUE("12:30:00")',12.5/24],['DATEDIF(DATE(2020,1,1),DATE(2024,1,1),"Y")',4],
 ['YEARFRAC(DATE(2024,1,1),DATE(2025,1,1),3)',366/365],['VALUE("12.5")',12.5],['NUMBERVALUE("2.500,27",",",".")',2500.27],
 ['FIXED(1234.567,2)','1,234.57'],['TEXT(12.5,"0.00")','12.50'],['TEXTBEFORE("A-B-C","-",2)','A-B'],['TEXTAFTER("A-B-C","-",-1)','C'],
 ['PERMUT(5,2)',20],['PERMUTATIONA(5,2)',25],['ROMAN(1999)','MCMXCIX'],['ARABIC("MCMXCIX")',1999],
 ['MULTINOMIAL(2,3,4)',1260],['SERIESSUM(2,0,1,{1;2;3})',17],
 ['SUMX2MY2(A1:A5,B1:B5)',-165],['SUMX2PY2(A1:A5,B1:B5)',275],['SUMXMY2(A1:A5,B1:B5)',55],
 ['AVERAGEA(C1:C5)',1.5],['MAXA(C1:C5)',5],['MINA(C1:C5)',0],['VARA(C1:C5)',17/3],['VARPA(C1:C5)',17/4],
 ['STDEVA(C1:C5)',Math.sqrt(17/3)],['STDEVPA(C1:C5)',Math.sqrt(17/4)],['TRIMMEAN(A1:A5,0.4)',3],['STEYX(B1:B5,A1:A5)',0],
 ['FISHER(0.5)',0.5493061443340548],['FISHERINV(0.5)',0.46211715726000974],
 ['BINOMDIST(2,4,0.5,FALSE)',0.375],['BINOM.DIST(2,4,0.5,TRUE)',0.6875],['CRITBINOM(10,0.5,0.5)',5],['BINOM.INV(10,0.5,0.5)',5],
 ['POISSON(3,2,FALSE)',Math.exp(-2)*8/6],['POISSON.DIST(3,2,TRUE)',Math.exp(-2)*(1+2+2+8/6)],
 ['EXPONDIST(2,0.5,TRUE)',1-Math.exp(-1)],['EXPON.DIST(2,0.5,FALSE)',0.5*Math.exp(-1)],
 ['WEIBULL(2,2,3,TRUE)',1-Math.exp(-4/9)],['WEIBULL.DIST(2,2,3,FALSE)',4/9*Math.exp(-4/9)],
 ['LOGNORMDIST(1,0,1)',0.5],['LOGNORM.DIST(1,0,1,FALSE)',1/Math.sqrt(2*Math.PI)],['LOGINV(0.5,0,1)',1],['LOGNORM.INV(0.5,0,1)',1],
 ['CONFIDENCE(0.05,2,100)',1.959963984540054/5],['CONFIDENCE.NORM(0.05,2,100)',1.959963984540054/5],
 ['GAMMALN(5)',Math.log(24)],['GAMMALN.PRECISE(5)',Math.log(24)],['GAMMA(5)',24],
 ['NEGBINOMDIST(2,3,0.5)',6/32],['NEGBINOM.DIST(2,3,0.5,TRUE)',0.5],['HYPGEOMDIST(1,2,3,5)',0.6],['HYPGEOM.DIST(1,2,3,5,TRUE)',0.7],
 ['CONVERT(1,"km","m")',1000],['COMPLEX(3,4)','3+4i'],['IMREAL("3+4i")',3],['IMAGINARY("3+4i")',4],['IMABS("3+4i")',5],
 ['IMARGUMENT("1+i")',Math.PI/4],['IMCONJUGATE("3+4i")','3-4i'],['IMSUB("3+4i","1+i")','2+3i'],['IMDIV("4+2i","2")','2+i'],
 ['IMEXP("0")','1'],['IMLN("1")','0'],['IMLOG10("100")','2'],['IMLOG2("8")','3'],['IMPOWER("1+i",2)','2i'],['IMSQRT("-4")','2i'],
 ['IMSIN("0")','0'],['IMCOS("0")','1'],['IMTAN("0")','0'],['IMSINH("0")','0'],['IMCOSH("0")','1'],
 ['IMSUM("1+i","2+3i")','3+4i'],['IMPRODUCT("1+i","1-i")','2'],
 ['DOLLARDE(1.02,16)',1.125],['DOLLARFR(1.125,16)',1.02],['CUMIPMT(0.1,2,100,1,2,0)',-15.23809523809524],['CUMPRINC(0.1,2,100,1,2,0)',-100]
];
const val=(v:Expected):CellValue=>typeof v==='number'?{kind:'number',value:v}:typeof v==='boolean'?{kind:'boolean',value:v}:{kind:'string',value:v};
function fixture(system:'1900'|'1904'='1900'){
 const d=createDocument('sheets','m48');d.dateSystem=system;const sh=d.sheets[0]!;sh.name='Data';d.sheets.push({id:'sheet-2',name:'Other Sheet',cells:{},rows:{},columns:{},merges:[]});
 const put=(row:number,col:number,value:Expected)=>{sh.cells[row+':'+col]={value:val(value)};};
 for(let i=1;i<=5;i++){put(i,1,i);put(i,2,i*2);}
 [5,true,'text',false].forEach((v,i)=>put(i+1,3,v));
 sh.cells['1:8']={value:{kind:'formula',source:'=1+1'}};
 return d;
}
function run(source:string,system:'1900'|'1904'='1900'){
 const d=fixture(system);d.sheets[0]!.cells['20:20']={value:{kind:'formula',source}};return new WorkbookCalculator().calculate(d).get('sheet-1',20,20);
}
function check(v:ReturnType<typeof run>,expected:Expected,source:string){
 assert.equal(v.state,'valid',source+' '+JSON.stringify(v));if(typeof expected==='number'){assert.equal(v.value?.kind,'number',source);assert.ok(Math.abs(v.value.value-expected)<=1e-9*Math.max(1,Math.abs(expected)),source+' '+v.value.value+' != '+expected);}else assert.deepEqual(v.value,val(expected),source);
}
for(const [source,expected]of cases)test('M48 '+source,()=>check(run('='+source),expected,source));
test('M48 every new registry name has an actual result; formula exchange and wizard metadata',()=>{
 assert.deepEqual(M48_FUNCTIONS.map(f=>f.name).sort(),cases.map(([f])=>f.split('(')[0]).sort());
 assert.equal(availableFormulaFunctions().length,367);assert.equal(Object.keys(BIFF8_FUNCTION_IDS).length,197);
 for(const f of M48_FUNCTIONS){assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
 assert.deepEqual(functionArgumentFields('ADDRESS',5).map(f=>f.name),['row_num','column_num','abs_num','a1','sheet_text']);
 validateCatalogs();
});
test('M48 context reference metadata is independent of values and correctly recalculated',()=>{
 const d=fixture(),sh=d.sheets[0]!,calc=new WorkbookCalculator();sh.cells['10:1']={value:{kind:'formula',source:'=ROW()'}};
 sh.cells['10:2']={value:{kind:'formula',source:'=COLUMN()'}};sh.cells['10:3']={value:{kind:'formula',source:'=ISFORMULA(H1)'}};
 sh.cells['10:4']={value:{kind:'formula',source:"=SHEET('Other Sheet'!A1)"}};sh.cells['10:5']={value:{kind:'formula',source:'=SHEETS()'}};
 sh.cells['12:1']={value:{kind:'formula',source:'=ROW(A2:A4)'}};sh.cells['12:3']={value:{kind:'formula',source:'=COLUMN(A1:C1)'}};
 sh.cells['16:1']={value:{kind:'formula',source:'=ROW(A16)'}};
 const first=calc.calculate(d);for(const [col,v]of [[1,10],[2,2],[3,true],[4,2],[5,2]] as const)check(first.get(sh.id,10,col),v,'context');
 check(first.get(sh.id,16,1),16,'self coordinate, not cycle');
 assert.deepEqual(first.get(sh.id,12,1).array?.values,[2,3,4].map(val));
 assert.deepEqual(first.get(sh.id,12,3).array?.values,[1,2,3].map(val));
 assert.deepEqual(first.evaluate(sh.id,'=ROW()+COLUMN()',{row:9,column:2}).value,val(11));
 const changed=structuredClone(d);changed.sheets[0]!.cells['1:8']={value:val(2)};
 check(calc.calculate(changed).get(sh.id,10,3),false,'formula replaced by same numeric value');
 check(run('=SHEET("Other Sheet")'),2,'sheet name');
});
test('M48 limits, error domains, units, locale-independent text and both date systems',()=>{
 assert.deepEqual(run('=BINOM.DIST(2,4,0.5,FALSE)').value,val(0.375));
 for(const [source,error]of [['BINOM.DIST(5,4,0.5,TRUE)','#NUM!'],['GAMMA(0)','#NUM!'],['DATEVALUE("2024-02-30")','#VALUE!'],['TIMEVALUE("25:00")','#VALUE!'],['NUMBERVALUE("1.2.3",".",",")','#VALUE!'],['CONVERT(1,"kg","m")','#N/A'],['IMDIV("1+i","0")','#NUM!'],['IMSUM("i","j")','#VALUE!'],['CUMIPMT(0,2,100,1,2,0)','#NUM!'],['TEXTAFTER("A","-")','#N/A']]){
  const result=run('='+source);assert.equal(result.state,'error',source);assert.deepEqual(result.value,{kind:'error',value:error},source);
 }
 assert.equal(run('=DATEVALUE("01/02/2024")').state,'unsupported');
 assert.equal(run('=YEARFRAC(DATE(2023,1,1),DATE(2024,1,1),1)').state,'unsupported');
 assert.equal(run('=CONVERT(1,"unadmitted_unit","m")').state,'unsupported');
 check(run('=DATEVALUE("2024-01-01")','1904'),45292-1462,'1904');
 check(run('=CONVERT(32,"F","C")'),0,'temperature');check(run('=CONVERT(1,"Mibyte","byte")'),1048576,'binary unit');
 check(run('=CONVERT(1,"cm^2","m^2")'),0.0001,'area prefix');
 check(run('=TEXTBEFORE("x-y","-",2,0,1)'),'x-y','end matching');
 check(run('=NUMBERVALUE("9%%",".",",")'),0.0009,'percent');
 check(run('=TEXTAFTER("A","-",1,0,0,"missing")'),'missing','fallback');
 check(run('=ADDRESS(2,3,4,FALSE,"Other Sheet")'),"'Other Sheet'!R[2]C[3]",'R1C1');
});
test('M48 all 89 names roundtrip in native XLSX with computed caches',()=>{
 const d=fixture(),sh=d.sheets[0]!;cases.forEach(([source],i)=>{sh.cells[(i+1)+':20']={value:{kind:'formula',source:'='+source}};});
 const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId);
 assert.deepEqual(opened.document.sheets[0]!.cells,sh.cells);
 const cache=new Map(opened.cachedValues);for(const [i,[source,expected]]of cases.entries()){const v=cache.get('sheet-1!'+(i+1)+':20');assert.ok(v,source);check({state:'valid',value:v},expected,source);}
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
});
test('M48 native BIFF8 subset with actual operand classes',()=>{
 const d=fixture(),sh=d.sheets[0]!;
 const oldCases=cases.filter(([source])=>isLegacyFormulaFunction(source.split('(')[0]!)&&!source.includes('{')).map(([s,e])=>[s,e] as [string,Expected]);
 [1,2,3].forEach((v,i)=>sh.cells[(i+1)+':9']={value:val(v)});
 oldCases.push(['SERIESSUM(2,0,1,I1:I3)',17]);
 assert.equal(new Set(oldCases.map(([s])=>s.split('(')[0])).size,M48_FUNCTIONS.filter(f=>isLegacyFormulaFunction(f.name)).length);
 for(const [i,[source]]of oldCases.entries())sh.cells[(i+1)+':20']={value:{kind:'formula',source:'='+source}};
 const bytes=writeLegacyXls(d),o=openLegacyXls(bytes,d.documentId),cache=new Map(o.cachedValues);
 for(const [i,[source,expected]]of oldCases.entries()){assert.equal(o.document.sheets[0]!.cells[(i+1)+':20']!.value.kind,'formula');const v=cache.get('sheet-1!'+(i+1)+':20');assert.ok(v,source);check({state:'valid',value:v},expected,source);}
});

test('M47 regression: imported static Rate names coexist with native RATE calls',()=>{
 const d=fixture();d.definedNames=[{name:'Rate',source:'=0.1'},{name:'Rate',sheetId:'sheet-2',source:'=0.2'}];
 d.sheets[0]!.cells['10:10']={value:{kind:'formula',source:'=Rate'}};
 d.sheets[0]!.cells['10:11']={value:{kind:'formula',source:'=RATE(2,0,100,-121)'}};
 d.sheets[1]!.cells['1:1']={value:{kind:'formula',source:'=Rate'}};
 const calc=new WorkbookCalculator().calculate(d);
 check(calc.get('sheet-1',10,10),0.1,'global Rate');check(calc.get('sheet-1',10,11),0.1,'builtin RATE');check(calc.get('sheet-2',1,1),0.2,'local Rate');
 const opened=openSheetsXlsx(writeSheetsXlsx(d),d.documentId);
 assert.deepEqual(opened.document.definedNames,d.definedNames);
 const collision=fixture();collision.definedNames=[{name:'Rate',source:'=LAMBDA(x,x+1)'}];
 assert.throws(()=>new WorkbookCalculator().calculate(collision),/ambiguous defined name/i);
});
