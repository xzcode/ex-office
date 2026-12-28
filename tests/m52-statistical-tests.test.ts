// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,formulaFunctionInfo,formulaToXlsx,formulaFromXlsx,BIFF8_FUNCTION_IDS} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {M52_FUNCTIONS} from '../packages/sheets/src/m52-catalog.js';
const num=(value:number):CellValue=>({kind:'number',value});
const fx=(source:string):CellValue=>({kind:'formula',source:'='+source});
function fixture(){
 const d=createDocument('sheets','m52'),s=d.sheets[0]!;
 const put=(c:number,values:number[])=>values.forEach((v,i)=>s.cells[(i+1)+':'+c]={value:num(v)});
 put(1,[6,7,9,15,21]);put(2,[20,28,31,38,40]);put(3,[3,6,7,8,6,5,4,2,1,9]);
 put(4,[1,2,3,6,6,6,7,8,9]);put(5,[0,1,2,3]);put(6,[.2,.3,.1,.4]);
 put(7,[10,20]);put(8,[20,10]);put(9,[15,15]);put(10,[15,15]);return d;
}
// Independent SciPy 1.17.0 oracle: f.cdf/sf, ttest_rel, ttest_ind,
// norm.sf and chi2.sf, plus documented Excel rank/probability examples.
const cases:readonly [string,number][]=[
 ['PERCENTRANK(D1:D9,5.43)',.351],
 ['PERCENTRANK.INC(D1:D9,7)',.75],
 ['PERCENTRANK.EXC(D1:D9,5.43)',.381],
 ['PROB(E1:E4,F1:F4,1,3)',.8],
 ['CHITEST(G1:H2,I1:J2)',.009823274507519235],
 ['CHISQ.TEST(G1:H2,I1:J2)',.009823274507519235],
 ['FTEST(A1:A5,B1:B5)',.6483178467861745],
 ['F.TEST(B1:B5,A1:A5)',.6483178467861745],
 ['TTEST(A1:A5,B1:B5,2,1)',.00024133958617302193],
 ['T.TEST(A1:A5,B1:B5,2,3)',.002866267025450931],
 ['ZTEST(C1:C10,4)',.09057419685136386],
 ['Z.TEST(C1:C10,4)',.09057419685136386],
 ['T.TEST(A1:A5,B1:B5,2,2)',.002515477478067663],
 ['T.TEST(A1:A5,B1:B5,1,3)',.002866267025450931/2],
 ['PROB(E1:E4,F1:F4,2)',.1],
 ['PERCENTRANK.EXC(D1:D9,5.43,1)',.3],
 ['PERCENTRANK.INC(D1:D9,1)',0],
 ['PERCENTRANK.INC(D1:D9,9)',1],
 ['F.TEST(A1:A5,A1:A5)',1],
 ['Z.TEST(A1:A5,11.6,2)',.5]
];
function close(value:CellValue|undefined,expected:number,label:string){
 assert.equal(value?.kind,'number',label+' '+JSON.stringify(value));
 if(value?.kind==='number')assert.ok(Math.abs(value.value-expected)<Math.max(1e-12,Math.abs(expected)*2e-9),label+': '+value.value+' != '+expected);
}
function book(cases:readonly [string,number][]){const d=fixture(),s=d.sheets[0]!;for(const [i,[f]]of cases.entries())s.cells[(i+1)+':20']={value:fx(f)};return d;}
test('M52 every new function has an independent numerical result and canonical exchange',()=>{
 assert.equal(M52_FUNCTIONS.length,12);assert.equal(availableFormulaFunctions().length,421);assert.equal(Object.keys(BIFF8_FUNCTION_IDS).length,213);
 const d=book(cases),r=new WorkbookCalculator().calculate(d);
 for(const [i,[f,v]]of cases.entries())close(r.get(d.sheets[0]!.id,i+1,20).value,v,f);
 for(const f of M52_FUNCTIONS){assert.ok(cases.some(([s])=>s.startsWith(f.name+'(')));assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
});
test('M52 positional collections, shape, error propagation and bounded profiles',()=>{
 const d=fixture(),s=d.sheets[0]!,r=new WorkbookCalculator().calculate(d);
 for(const [source,error]of [
 ['PERCENTRANK(D1:D9,10)','#N/A'],['PERCENTRANK(D1:D9,5,0)','#NUM!'],
 ['PROB(E1:E4,F1:F3,1)','#N/A'],['PROB(E1:E3,F1:F3,1)','#NUM!'],
 ['CHISQ.TEST(G1:H2,I1:J1)','#N/A'],['CHISQ.TEST({1,2},{0,2})','#DIV/0!'],
 ['F.TEST({1,1},{2,3})','#DIV/0!'],['T.TEST(A1:A5,B1:B4,2,1)','#N/A'],
 ['T.TEST(A1:A5,B1:B5,3,1)','#NUM!'],['Z.TEST(K1:K5,2)','#N/A'],
 ['Z.TEST(A1:A5,2,0)','#DIV/0!'],['Z.TEST(A1:A5,1/0)','#DIV/0!']
 ] as const)assert.deepEqual(r.evaluate(s.id,'='+source).value,{kind:'error',value:error},source);
 assert.equal(r.evaluate(s.id,'=PERCENTRANK.INC(D1:D9,6.5)').state,'unsupported');
 assert.equal(r.evaluate(s.id,'=T.TEST({1,2,"x"},{2,3,4},2,1)').state,'unsupported');
 close(r.evaluate(s.id,'=F.TEST({6,7,9,15,21,"x"},{20,28,31,38,40})').value,.6483178467861745,'ignore sample text');
});
test('M52 range edits invalidate statistical formulas and downstream scalar dependencies',()=>{
 const d=fixture(),s=d.sheets[0]!,calc=new WorkbookCalculator();s.cells['1:20']={value:fx('PROB(E1:E4,F1:F4,2)')};s.cells['2:20']={value:fx('T1*10')};
 const first=calc.calculate(d);close(first.get(s.id,1,20).value,.1,'initial');close(first.get(s.id,2,20).value,1,'dependent');
 const edited=structuredClone(d);edited.sheets[0]!.cells['3:6']={value:num(.2)};edited.sheets[0]!.cells['4:6']={value:num(.3)};
 const next=calc.calculate(edited);close(next.get(s.id,1,20).value,.2,'edited');close(next.get(s.id,2,20).value,2,'dependent edited');
});
test('M52 native XLSX result and source roundtrip for all statistical tests',()=>{
 const d=book(cases),bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId),cache=new Map(opened.cachedValues);
 assert.deepEqual(opened.document.sheets[0]!.cells,d.sheets[0]!.cells);
 for(const [i,[f,v]]of cases.entries())close(cache.get(d.sheets[0]!.id+'!'+(i+1)+':20'),v,f);
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
});
test('M52 native BIFF8 compatibility IDs, reference/array operands and numeric caches',()=>{
 const old=cases.filter(([f])=>Object.hasOwn(BIFF8_FUNCTION_IDS,f.split('(')[0]!)),d=book(old);
 assert.equal(new Set(old.map(([f])=>f.split('(')[0])).size,6);
 const opened=openLegacyXls(writeLegacyXls(d),d.documentId),cache=new Map(opened.cachedValues);
 for(const [i,[f,v]]of old.entries()){assert.equal(opened.document.sheets[0]!.cells[(i+1)+':20']?.value.kind,'formula');close(cache.get(d.sheets[0]!.id+'!'+(i+1)+':20'),v,f);}
});
