// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,formulaFunctionInfo,formulaFromXlsx,formulaToXlsx,createCalculationUpdate,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {M52_ENGINEERING_FUNCTIONS} from '../packages/sheets/src/m52-engineering-catalog.js';
const num=(value:number)=>({kind:'number' as const,value});
const str=(value:string)=>({kind:'string' as const,value});
const fx=(source:string):CellValue=>({kind:'formula',source});
const error=(value:'#N/A'|'#VALUE!'|'#NUM!'|'#SPILL!')=>({kind:'error',value});
// Independent SciPy special-function oracle (binary64, not Excel's
// documented rounded approximation). Small values checked relatively.
const cases:readonly [string,number][]=[
 ['=BESSELJ(1.9,2)',0.32992572769238715],
 ['=BESSELJ(0.01,0)',0.99997500015624952],
 ['=BESSELJ(0.05,5)',8.1371731606731082e-11],
 ['=BESSELJ(5,0)',-0.17759677131433835],
 ['=BESSELJ(12,3)',0.19513693953109265],
 ['=BESSELJ(30,8)',0.062890853316458523],
 ['=BESSELJ(100,32)',-0.062400210627202468],
 ['=BESSELJ(2,32)',3.6869049594995339e-36],
 ['=BESSELI(1.5,1)',0.98166642857790776],
 ['=BESSELI(0.05,5)',8.1388685816820162e-11],
 ['=BESSELI(12,3)',12832.893041964438],
 ['=BESSELI(30,8)',265912658948.35513],
 ['=BESSELI(100,32)',6.5319201063921206e+39],
 ['=BESSELI(2,32)',3.9172639317691181e-36],
 ['=BESSELK(1.5,1)',0.2773878004568438],
 ['=BESSELK(0.01,0)',4.7212447301610947],
 ['=BESSELK(0.05,5)',1228608019.9979167],
 ['=BESSELK(12,3)',3.1516302341358626e-06],
 ['=BESSELK(30,8)',6.0565817824131851e-14],
 ['=BESSELK(100,0)',4.6566282291759032e-45],
 ['=BESSELK(100,32)',7.2905774837195615e-43],
 ['=BESSELK(2,32)',3.9809781555010278e+33],
 ['=BESSELY(2.5,1)',0.14591813796678579],
 ['=BESSELY(0.01,0)',-3.0054556370836463],
 ['=BESSELY(0.05,5)',-782400620.01530063],
 ['=BESSELY(12,3)',0.12900614368007837],
 ['=BESSELY(30,8)',-0.13437937229341251],
 ['=BESSELY(100,32)',-0.053156157138200454],
 ['=BESSELY(2,32)',-2.7032669741865594e+33],
];
function close(v:CellValue|undefined,expected:number,source:string){assert.equal(v?.kind,'number',source+' '+JSON.stringify(v));if(v?.kind==='number')assert.ok(Math.abs(v.value-expected)<=Math.max(1e-300,Math.abs(expected)*2e-10),source+' '+v.value+' != '+expected);}
test('M52e Bessel numerical oracle, guarded domains and registry',()=>{
 const d=createDocument('sheets','bessel'),s=d.sheets[0]!,r=new WorkbookCalculator().calculate(d);
 assert.equal(availableFormulaFunctions().length,455);
 for(const f of M52_ENGINEERING_FUNCTIONS){assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
 for(const [source,expected]of cases)close(r.evaluate(s.id,source).value,expected,source);
 close(r.evaluate(s.id,'=BESSELJ(-1.5,1.9)').value,-0.55793650791009952,'negative argument, truncated order');
 close(r.evaluate(s.id,'=BESSELI(-1.5,1)').value,-0.98166642857790776,'I parity');
 assert.deepEqual(r.evaluate(s.id,'=BESSELJ(0,0)').value,num(1));assert.deepEqual(r.evaluate(s.id,'=BESSELJ(0,2)').value,num(0));
 for(const f of ['=BESSELJ(1,-0.1)','=BESSELI(1,-1)','=BESSELK(0,1)','=BESSELY(-1,1)'])assert.deepEqual(r.evaluate(s.id,f).value,error('#NUM!'),f);
 assert.deepEqual(r.evaluate(s.id,'=BESSELJ("bad",1)').value,error('#VALUE!'));
 assert.equal(r.evaluate(s.id,'=BESSELJ(1000,1)').state,'unsupported');
 assert.equal(r.evaluate(s.id,'=BESSELK(1,33)').state,'unsupported');
});
test('M52e RANDARRAY defaults, bounded integer spill, deterministic stabilization and recalc',()=>{
 const d=createDocument('sheets','random-arrays'),s=d.sheets[0]!;
 s.cells['1:1']={value:fx('=RANDARRAY(2,3,1,10,TRUE)')};
 s.cells['1:5']={value:fx('=SUM(A1#)')};
 const sequence=[0,.1,.3,.55,.8,.999];let draws=0;
 const calc=new WorkbookCalculator();
 let r=calc.calculate(d,{random:()=>sequence[draws++%sequence.length]!});
 assert.deepEqual(r.get(s.id,1,1).array?.values,[1,2,4,6,9,10].map(num));
 assert.deepEqual(r.get(s.id,1,5).value,num(32));assert.equal(draws,6);
 r=calc.calculate(d,{random:()=>.5});assert.deepEqual(r.get(s.id,1,1).array?.values,Array(6).fill(num(6)));assert.deepEqual(r.get(s.id,1,5).value,num(36));
 const preview=new WorkbookCalculator().calculate(createDocument('sheets','rand-preview'),{random:()=>.25});
 assert.deepEqual(preview.evaluate('sheet-1','=RANDARRAY()').array?.values,[num(.25)]);
 assert.deepEqual(preview.evaluate('sheet-1','=RANDARRAY(1,2,-2,2)').array?.values,[num(-1),num(-1)]);
 for(const source of ['=RANDARRAY(0,2)','=RANDARRAY(1,1,4,4)','=RANDARRAY(1,1,0.1,0.2,TRUE)'])assert.deepEqual(preview.evaluate('sheet-1',source).value,error('#VALUE!'),source);
 const blocked=structuredClone(d);blocked.sheets[0]!.cells['2:2']={value:num(99)};
 assert.deepEqual(calc.calculate(blocked,{random:()=>.5}).get(s.id,1,1).value,error('#SPILL!'));
});
test('M52e FORMULATEXT reads source without evaluating it, including self and named range',()=>{
 const d=createDocument('sheets','formula-text'),s=d.sheets[0]!;s.name='Data';
 s.cells['1:1']={value:fx('=1/0')};s.cells['2:1']={value:num(2)};
 s.cells['1:2']={value:fx('=FORMULATEXT(A1)')};
 s.cells['2:2']={value:fx('=FORMULATEXT(B2)')};
 s.cells['3:2']={value:fx('=FORMULATEXT(A2)')};
 d.definedNames=[{name:'FirstFormula',source:'=Data!$A$1:$A$2'}];
 s.cells['4:2']={value:fx('=FORMULATEXT(FirstFormula)')};
 const calc=new WorkbookCalculator();let r=calc.calculate(d);
 assert.deepEqual(r.get(s.id,1,2).value,str('=1/0'));assert.deepEqual(r.get(s.id,2,2).value,str('=FORMULATEXT(B2)'));
 assert.deepEqual(r.get(s.id,3,2).value,error('#N/A'));assert.deepEqual(r.get(s.id,4,2).value,str('=1/0'));
 assert.deepEqual(r.evaluate(s.id,'=FORMULATEXT(A1:B2)').value,str('=1/0'));
 assert.deepEqual(r.evaluate(s.id,'=FORMULATEXT(42)').value,error('#VALUE!'));
 const changed=structuredClone(d);changed.sheets[0]!.cells['1:1']={value:fx('=2+3')};
 r=calc.calculate(changed);assert.deepEqual(r.get(s.id,1,2).value,str('=2+3'));
});
test('M52e protected hidden formula source is redacted across full/packed and visibility change transport',()=>{
 const d=createDocument('sheets','hidden-text'),s=d.sheets[0]!;
 s.cells['1:1']={value:fx('=12345+67890'),protection:{hidden:true}};
 s.cells['1:2']={value:fx('=FORMULATEXT(A1)')};
 let worker=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,0)));
 const calc=new WorkbookCalculator();assert.deepEqual(calc.calculate(worker.document).get(s.id,1,2).value,str('=12345+67890'));
 const locked=structuredClone(d);locked.sheets[0]!.protection={};
 const update=createCalculationUpdate({document:d,revision:0},locked,1);
 assert.equal(update.kind,'full');worker=applyCalculationUpdate(worker,update);
 assert.deepEqual(worker.document.sheets[0]!.hiddenFormulas,['1:1']);
 assert.deepEqual(calc.calculate(worker.document).get(s.id,1,2).value,error('#N/A'));
 assert.deepEqual(new WorkbookCalculator().calculate(locked).get(s.id,1,2).value,error('#N/A'));
 const packed=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,locked,2)));
 assert.deepEqual(calc.calculate(packed.document).get(s.id,1,2).value,error('#N/A'));
 assert.deepEqual(calc.calculate(d).get(s.id,1,2).value,str('=12345+67890'));
 const bytes=writeSheetsXlsx(locked),opened=openSheetsXlsx(bytes,locked.documentId),cache=new Map(opened.cachedValues);
 assert.deepEqual(cache.get(s.id+'!1:2'),error('#N/A'));
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
});
test('M52e native XLSX canonical source, dynamic metadata and no-op roundtrip',()=>{
 const d=createDocument('sheets','m52e-file'),s=d.sheets[0]!;
 s.cells['1:1']={value:fx('=BESSELJ(1.9,2)')};s.cells['2:1']={value:fx('=FORMULATEXT(A1)')};s.cells['4:1']={value:fx('=RANDARRAY(2,2,1,10,TRUE)')};
 const bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId),cache=new Map(o.cachedValues);
 close(cache.get(s.id+'!1:1'),0.32992572769238715,'native Bessel');
 assert.deepEqual(cache.get(s.id+'!2:1'),str('=BESSELJ(1.9,2)'));
 assert.equal(o.document.sheets[0]!.cells['5:2'],undefined);
 assert.deepEqual(o.document.sheets[0]!.cells['4:1'].value,fx('=RANDARRAY(2,2,1,10,TRUE)'));
 assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
});
