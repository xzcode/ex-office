// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,BIFF8_FUNCTION_IDS,formulaFunctionInfo,functionArgumentFields,formulaToXlsx,formulaFromXlsx,dateToSerial} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {M52_FINANCE_FUNCTIONS} from '../packages/sheets/src/m52-finance-catalog.js';
type System='1900'|'1904';
const num=(value:number):CellValue=>({kind:'number',value});
const fx=(source:string):CellValue=>({kind:'formula',source});
const close=(actual:CellValue|undefined,expected:number,source:string,tolerance=2e-9)=>{
 assert.equal(actual?.kind,'number',source+' '+JSON.stringify(actual));
 if(actual?.kind==='number')assert.ok(Math.abs(actual.value-expected)<=Math.max(1e-10,Math.abs(expected)*tolerance),source+': '+actual.value+' != '+expected);
};
// Microsoft's published examples plus independently evaluated cash-flow
// and calendar fixtures, not a live reference Excel run.
const schedule='DATE(2024,2,15),DATE(2026,11,15),2';
function cases(s:System):readonly [string,number][]{
 const p=dateToSerial(2023,11,15,s),n=dateToSerial(2024,5,15,s);
 return [
 ['=COUPDAYBS('+schedule+',0)',90],['=COUPDAYS('+schedule+',0)',180],
 ['=COUPDAYSNC('+schedule+',0)',90],['=COUPNCD('+schedule+',0)',n],['=COUPPCD('+schedule+',0)',p],['=COUPNUM('+schedule+',0)',6],
 ['=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)',94.63436162132213],
 ['=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)',0.06500000688065488],
 ['=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)',10.919145281591913],
 ['=MDURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)',10.448942853198004],
 ['=ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)',100*75/365],
 ['=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)',99.98449887555694],
 ['=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)',0.060954333691538576],
 ['=VDB(2400,300,10,0,1)',480],
 ['=VDB(2400,300,3650,0,1)',4800/3650],
 ['=VDB(2400,300,120,6,18)',396.30605326475205],
 ['=VDB(2400,300,120,6,18,1.5)',311.80893665823294],
 ['=VDB(2400,300,10,0,0.875,1.5)',315],
 ['=VDB(1000,100,5,0,5)',900],
 ['=VDB(1000,0,5,0,5,2,TRUE)',1000*(1-.6**5)],
 ['=VDB(1000,0,5,0.5,1.5,2,TRUE)',320],
 ['=ACCRINTM(DATE(2024,1,1),DATE(2024,7,1),0.1,,2)',100*182/360],
 ];
}
test('M52c fourteen real financial functions, independent published examples, native date systems and catalog',()=>{
 assert.ok(M52_FINANCE_FUNCTIONS.length>=14);assert.ok(availableFormulaFunctions().length>=444);assert.ok(Object.keys(BIFF8_FUNCTION_IDS).length>=215);
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','finance-'+system);d.dateSystem=system;const s=d.sheets[0]!,r=new WorkbookCalculator().calculate(d);
  for(const [f,e]of cases(system))close(r.evaluate(s.id,f).value,e,f);
 }
 for(const f of M52_FINANCE_FUNCTIONS.slice(0,14)){assert.ok(cases('1900').some(([source])=>source.startsWith('='+f.name+'(')));assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
 assert.equal(formulaFunctionInfo('COUPNCD')?.scope,'date-serial');
 assert.deepEqual(functionArgumentFields('PRICE',7).map(f=>f.kind),['date','date','number','number','number','number','number']);
 assert.equal(functionArgumentFields('VDB',7)[6]?.defaultValue,'FALSE');
});
test('M52c coupon dates anchored to maturity, frequency and five day-count profiles',()=>{
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','coupon-'+system);d.dateSystem=system;const r=new WorkbookCalculator().calculate(d),id=d.sheets[0]!.id;
  for(const [basis,a,e,nc]of [[0,90,180,90],[1,92,182,90],[2,92,180,90],[3,92,182.5,90],[4,90,180,90]]){
   for(const [name,value]of [['COUPDAYBS',a],['COUPDAYS',e],['COUPDAYSNC',nc]] as const)close(r.evaluate(id,'='+name+'('+schedule+','+basis+')').value,value,name+' '+basis);
  }
  close(r.evaluate(id,'=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)').value,181,'published actual period');
  close(r.evaluate(id,'=COUPNCD(DATE(2024,2,29),DATE(2025,8,31),2,1)').value,dateToSerial(2024,8,31,system),'month-end next');
  close(r.evaluate(id,'=COUPPCD(DATE(2024,2,29),DATE(2025,8,31),2,1)').value,dateToSerial(2024,2,29,system),'exact coupon previous');
  close(r.evaluate(id,'=COUPDAYBS(DATE(2024,2,29),DATE(2025,8,31),2,1)').value,0,'exact coupon accrued days');
  close(r.evaluate(id,'=COUPNUM(DATE(2024,5,15),DATE(2026,11,15),4,0)').value,10,'quarterly coupon count');
  close(r.evaluate(id,'=COUPNUM(DATE(2024,5,15),DATE(2026,11,15),1,0)').value,3,'annual coupon count');
 }
});
test('M52c single coupon simple yield, multi-coupon inverse and maturity yield roundtrips',()=>{
 const d=createDocument('sheets','price-yield'),r=new WorkbookCalculator().calculate(d),id=d.sheets[0]!.id;
 const args='DATE(2024,2,15),DATE(2024,5,15),0.06';
 close(r.evaluate(id,'=PRICE('+args+',0.08,100,2,0)').value,103/1.02-1.5,'single coupon price');
 close(r.evaluate(id,'=YIELD('+args+',PRICE('+args+',0.08,100,2,0),100,2,0)').value,.08,'single yield inverse');
 for(const basis of [0,1,2,3,4]){
  const args='DATE(2024,2,15),DATE(2026,11,15),0.06';
  for(const y of [0,.025,.08,.3])close(r.evaluate(id,'=YIELD('+args+',PRICE('+args+','+y+',100,2,'+basis+'),100,2,'+basis+')').value,y,'yield inverse '+basis+' '+y);
 }
 const m='DATE(2024,2,15),DATE(2024,8,15),DATE(2024,1,15),0.06';
 close(r.evaluate(id,'=YIELDMAT('+m+',PRICEMAT('+m+',0.07,1),1)').value,.07,'maturity yield inverse');
});
test('M52c controlled errors and explicitly unadmitted financial edge profiles',()=>{
 const d=createDocument('sheets','finance-errors'),r=new WorkbookCalculator().calculate(d),id=d.sheets[0]!.id;
 for(const [f,e]of [
 ['=COUPNUM(DATE(2024,1,1),DATE(2025,1,1),3)','#NUM!'],
 ['=COUPDAYS(DATE(2024,1,1),DATE(2024,1,1),2)','#NUM!'],
 ['=COUPDAYBS(DATE(2024,1,1),DATE(2025,1,1),2,5)','#NUM!'],
 ['=PRICE(DATE(2024,1,1),DATE(2025,1,1),0.05,-0.1,100,2)','#NUM!'],
 ['=YIELD(DATE(2024,1,1),DATE(2025,1,1),0.05,0,100,2)','#NUM!'],
 ['=ACCRINTM(DATE(2024,1,1),DATE(2025,1,1),0,1000)','#NUM!'],
 ['=VDB(100,10,5,2,1)','#NUM!'],['=VDB(100,10,5,0,6)','#NUM!'],
 ['=VDB(100,10,5,0,1,2,"bad")','#VALUE!'],['=PRICE(1/0,2,3,4,5,6)','#DIV/0!']
 ] as const)assert.deepEqual(r.evaluate(id,f).value,{kind:'error',value:e},f);
 for(const f of ['=COUPDAYS(DATE(2024,2,29),DATE(2025,8,31),2,0)','=VDB(100,10,5,0.5,2)','=VDB(100,10,5.5,0,1)','=ACCRINTM(DATE(2024,1,1),DATE(2025,1,1),0.1,1000,1)','=COUPNUM("2024-01-01",DATE(2025,1,1),2)'])assert.equal(r.evaluate(id,f).state,'unsupported',f);
});
test('M52c financial formulas source and cached native XLSX values in both date systems; native VDB BIFF8',()=>{
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','finance-native-'+system);d.dateSystem=system;const s=d.sheets[0]!;
  for(const [i,[source]]of cases(system).entries())s.cells[(i+1)+':1']={value:fx(source)};
  const bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId),cache=new Map(o.cachedValues);
  assert.deepEqual(o.document.sheets[0]!.cells,s.cells);
  for(const [i,[f,e]]of cases(system).entries())close(cache.get(s.id+'!'+(i+1)+':1'),e,f);
  assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 }
 const d=createDocument('sheets','finance-xls'),s=d.sheets[0]!;
 s.cells['1:1']={value:fx('=VDB(2400,300,10,0,1)')};s.cells['2:1']={value:fx('=VDB(2400,300,10,0,0.875,1.5)')};
 const o=openLegacyXls(writeLegacyXls(d),d.documentId),cache=new Map(o.cachedValues);
 for(const [i,e]of [480,315].entries())close(cache.get(s.id+'!'+(i+1)+':1'),e,'VDB BIFF8');
});
