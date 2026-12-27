// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,formulaFunctionInfo,formulaToXlsx,formulaFromXlsx,BIFF8_FUNCTION_IDS,functionArgumentFields} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {M50_FUNCTIONS} from '../packages/sheets/src/m50-catalog.js';
// Independent oracle values from SciPy 1.17.0 distribution cdf/pdf/ppf/sf/isf.
// No SciPy runtime dependency or production code is used.
export const oracle:readonly [string,number][]=[
["BETADIST(0.37,2.4,5.1)", 0.645120811111271],
["BETAINV(0.92,2.4,5.1)", 0.5658593455817307],
["BETA.DIST(12,2.4,5.1,FALSE,10,20)", 0.2269680580233408],
["BETA.INV(0.02,2.4,5.1,10,20)", 10.574699150763509],
["GAMMADIST(8.2,3.3,2.1,TRUE)", 0.6902554942210829],
["GAMMAINV(0.97,3.3,2.1)", 15.642737600781913],
["GAMMA.DIST(8.2,3.3,2.1,FALSE)", 0.0820238545036808],
["GAMMA.INV(0.02,3.3,2.1)", 1.4566712512227102],
["CHIDIST(17.2,5)", 0.0041357021891052885],
["CHIINV(0.01,5)", 15.086272469388991],
["CHISQ.DIST(2.3,5,FALSE)", 0.14687298145399147],
["CHISQ.DIST.RT(17.2,5)", 0.0041357021891052885],
["CHISQ.INV(0.98,5)", 13.38822259903634],
["CHISQ.INV.RT(0.01,5)", 15.086272469388991],
["FDIST(2.3,5,11)", 0.1159739572508101],
["FINV(0.025,5,11)", 4.043998222068689],
["F.DIST(2.3,5,11,FALSE)", 0.11485607170766385],
["F.DIST.RT(2.3,5,11)", 0.1159739572508101],
["F.INV(0.98,5,11)", 4.335696426797103],
["F.INV.RT(0.025,5,11)", 4.043998222068689],
["TDIST(2.3,11,2)", 0.04203192666870379],
["TINV(0.025,11)", 2.5930926825393623],
["T.DIST(-2.3,11,TRUE)", 0.021015963334351895],
["T.DIST.RT(2.3,11)", 0.021015963334351895],
["T.DIST.2T(2.3,11)", 0.04203192666870379],
["T.INV(0.02,11)", -2.3281398334814627],
["T.INV.2T(0.025,11)", 2.5930926825393623],
["CONFIDENCE.T(0.05,2.1,25)", 0.8668373958837708],
["CHISQ.DIST.RT(100,5)", 5.285148360943219e-20],
["F.DIST.RT(1E8,5,11)", 1.0066988222426153e-41],
["T.DIST.RT(100,9)", 2.536544883104282e-15],
["GAMMA.DIST(10010,10000,1,TRUE)", 0.5411374628925099],
["BETA.DIST(0.33,8000,1600,TRUE)", 0],
["BETA.DIST(0.835,8000,1600,TRUE)", 0.6675844253316467],
["T.INV.2T(0.000001,1)", 636619.7723670577],
["BETA.INV(0.00001,0.25,3)", 2.5571126352690155e-21],
["GAMMA.INV(0.00001,0.5,2)", 1.5707963268771464e-10],
["F.INV.RT(0.00000001,5,11)", 97.40770993899817],
["T.DIST(-2.3,11,FALSE)", 0.03697283951519387],
["CHISQ.DIST(8,10,TRUE)", 0.3711630648201266],
["F.DIST(2.3,5,11,TRUE)", 0.8840260427491899],
];
const t=182/360,billDays=91;
const finance:readonly [string,number][]=[
 ['DISC(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',.05/t],
 ['INTRATE(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',5/95/t],
 ['RECEIVED(DATE(2024,1,1),DATE(2024,7,1),95,0.05,2)',95/(1-.05*t)],
 ['PRICEDISC(DATE(2024,1,1),DATE(2024,7,1),0.05,100,2)',100*(1-.05*t)],
 ['YIELDDISC(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',5/95/t],
 ['TBILLPRICE(DATE(2024,1,1),DATE(2024,4,1),0.05)',100*(1-.05*billDays/360)],
 ['TBILLYIELD(DATE(2024,1,1),DATE(2024,4,1),98)',2/98*360/billDays],
 ['TBILLEQ(DATE(2024,1,1),DATE(2024,4,1),0.05)',365*.05/(360-.05*billDays)],
 ['DISC(DATE(2024,1,1),DATE(2024,7,1),95,100)',.1],
 ['DISC(DATE(2024,1,1),DATE(2024,7,1),95,100,1)',.05*366/182],
 ['DISC(DATE(2024,1,1),DATE(2024,7,1),95,100,3)',.05*365/182],
 ['DISC(DATE(2024,1,1),DATE(2024,7,1),95,100,4)',.1],
];
const all=[...oracle,...finance];
const fx=(source:string):CellValue=>({kind:'formula',source:'='+source});
function workbook(cases:readonly [string,number][],system:'1900'|'1904'='1900'){
 const d=createDocument('sheets','m50-'+system);d.dateSystem=system;
 for(const [i,[source]]of cases.entries())d.sheets[0]!.cells[(i+1)+':2']={value:fx(source)};
 return d;
}
function close(actual:CellValue|undefined,expected:number,source:string){
 assert.equal(actual?.kind,'number',source+' '+JSON.stringify(actual));
 if(actual?.kind==='number')assert.ok(Math.abs(actual.value-expected)<=Math.max(Math.abs(expected)*2e-9,1e-300),source+' '+actual.value+' != '+expected);
}
test('M50 all 36 new registered names have independent numeric cases and wizard metadata',()=>{
 assert.equal(M50_FUNCTIONS.length,36);assert.equal(availableFormulaFunctions().length,409);
 assert.equal(Object.keys(BIFF8_FUNCTION_IDS).length,207);
 const names=new Set(all.map(([f])=>f.split('(')[0]));
 for(const f of M50_FUNCTIONS){assert.ok(names.has(f.name),f.name);assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
 assert.deepEqual(functionArgumentFields('BETA.DIST',6).map(f=>f.name),['x','alpha','beta','cumulative','A','B']);
});
test('M50 independent probability oracle: densities, left/right tails, quantiles and high shapes',()=>{
 const d=workbook(oracle),result=new WorkbookCalculator().calculate(d);
 for(const [i,[source,expected]]of oracle.entries())close(result.get(d.sheets[0]!.id,i+1,2).value,expected,source);
});
test('M50 discounted-security profiles, all five day counts and 1900/1904 systems',()=>{
 for(const s of ['1900','1904'] as const){
  const d=workbook(finance,s),result=new WorkbookCalculator().calculate(d);
  for(const [i,[source,expected]]of finance.entries())close(result.get(d.sheets[0]!.id,i+1,2).value,expected,source);
 }
});
test('M50 invalid domains, optional arguments, explicit unsupported boundaries and lazy branch',()=>{
 const d=workbook([]),s=d.sheets[0]!,r=new WorkbookCalculator().calculate(d);
 for(const [source,error]of [
 ['BETA.DIST(2,2,3,TRUE)','#NUM!'],['BETAINV(0,2,3)','#NUM!'],['GAMMA.DIST(-1,2,3,TRUE)','#NUM!'],
 ['CHISQ.DIST(1,0,TRUE)','#NUM!'],['F.INV(1.1,2,3)','#NUM!'],['T.DIST.RT(-1,2)','#NUM!'],
 ['TDIST(2,3,4)','#NUM!'],['T.INV(0,2)','#NUM!'],['CONFIDENCE.T(0.1,1,1)','#DIV/0!'],
 ['BETA.DIST(0.2,2,3,"bad")','#VALUE!'],['DISC(DATE(2024,7,1),DATE(2024,1,1),95,100,2)','#NUM!'],
 ['DISC(DATE(2024,1,1),DATE(2024,7,1),95,100,9)','#NUM!'],['RECEIVED(DATE(2024,1,1),DATE(2024,7,1),95,4,2)','#NUM!'],
 ['TBILLPRICE(DATE(2024,1,1),DATE(2025,2,1),0.05)','#NUM!'],['GAMMA.INV(1/0,2,3)','#DIV/0!']
 ] as const)assert.deepEqual(r.evaluate(s.id,'='+source).value,{kind:'error',value:error},source);
 for(const source of ['BETA.INV(1E-14,2,3)','GAMMA.DIST(1,10001,2,TRUE)','TBILLEQ(DATE(2024,1,1),DATE(2024,10,1),0.05)','DISC(DATE(2024,1,1),DATE(2025,1,1),95,100,1)'])assert.equal(r.evaluate(s.id,'='+source).state,'unsupported',source);
 for(const [source,n]of [['BETA.DIST(12,2,2,TRUE,10,14)',.5],['BETA.DIST(0,1,2,FALSE)',2],['BETA.DIST(1,2,1,FALSE)',2],['T.INV(0.5,5)',0],['GAMMA.INV(0,2,3)',0],['IF(FALSE,GAMMA.DIST(-1,2,3,TRUE),7)',7]] as const)close(r.evaluate(s.id,'='+source).value,n,source);
});
test('M50 native XLSX source/cache roundtrip for all names and both date systems',()=>{
 for(const system of ['1900','1904'] as const){
  const d=workbook(all,system),s=d.sheets[0]!,bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId),cache=new Map(opened.cachedValues);
  assert.deepEqual(opened.document.sheets[0]!.cells,s.cells);
  for(const [i,[source,expected]]of all.entries())close(cache.get(s.id+'!'+(i+1)+':2'),expected,source);
  assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 }
});
test('M50 ten native BIFF8 compatibility names, actual encoded formulas and cached values',()=>{
 const cases=oracle.filter(([f])=>Object.hasOwn(BIFF8_FUNCTION_IDS,f.split('(')[0]!)),d=workbook(cases),s=d.sheets[0]!;
 assert.equal(new Set(cases.map(([f])=>f.split('(')[0])).size,10);
 const opened=openLegacyXls(writeLegacyXls(d),d.documentId),cache=new Map(opened.cachedValues);
 for(const [i,[source,expected]]of cases.entries()){
  assert.equal(opened.document.sheets[0]!.cells[(i+1)+':2']?.value.kind,'formula');
  close(cache.get(s.id+'!'+(i+1)+':2'),expected,source);
 }
});
