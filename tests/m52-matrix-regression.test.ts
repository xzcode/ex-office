// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,BIFF8_FUNCTION_IDS,formulaFromXlsx,formulaToXlsx,formulaFunctionInfo} from '@office-ex/sheets';
import {openSheetsXlsx,writeSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {openLegacyXls,writeLegacyXls} from '@office-ex/format-service';
import {M52_ARRAY_FUNCTIONS} from '../packages/sheets/src/m52-array-catalog.js';
const number=(value:number):Extract<CellValue,{kind:'number'}>=>({kind:'number',value});
const fx=(source:string):CellValue=>({kind:'formula',source});
const nums=(a:number[])=>a.map(number);
function fixture(){
 const d=createDocument('sheets','matrix-regression'),s=d.sheets[0]!;
 const col=(c:number,v:number[])=>v.forEach((value,i)=>s.cells[(i+1)+':'+c]={value:number(value)});
 col(1,[4,8,10,10,17,22]);col(2,[1,2,3,4,5,6]);col(3,[0,1,1,0,2,3]);col(4,[7,8]);col(5,[4,2]);
 col(6,[2,4,6,8,10]);col(7,[2,4,8,16]);col(8,[0,2,2,3,5,9]);col(9,[2,4,6]);
 return d;
}
function close(v:CellValue|undefined,x:number,label:string){
 assert.equal(v?.kind,'number',label+' '+JSON.stringify(v));
 if(v?.kind==='number')assert.ok(Math.abs(v.value-x)<=Math.max(1e-11,Math.abs(x)*3e-9),label+': '+v.value+' != '+x);
}
test('M52b all 9 matrix/regression registry names and canonical exchange',()=>{
 assert.equal(M52_ARRAY_FUNCTIONS.length,9);assert.equal(availableFormulaFunctions().length,430);assert.equal(Object.keys(BIFF8_FUNCTION_IDS).length,214);
 for(const f of M52_ARRAY_FUNCTIONS){assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
});
test('M52b matrix determinant, inverse, multiplication, identity and invalid inputs',()=>{
 const d=fixture(),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 const a=(f:string,rows:number,columns:number,expected:number[])=>{const v=r.evaluate(id,f);assert.equal(v.array?.rows,rows,f);assert.equal(v.array?.columns,columns,f);expected.forEach((x,i)=>close(v.array?.values[i],x,f));};
 close(r.evaluate(id,'=MDETERM({1,2;3,4})').value,-2,'determinant');
 close(r.evaluate(id,'=MDETERM({0,2;1,0})').value,-2,'row pivot');
 close(r.evaluate(id,'=MDETERM({1,2;2,4})').value,0,'singular det');
 a('=MINVERSE({1,2;3,4})',2,2,[-2,1,1.5,-.5]);
 a('=MMULT({1,2;3,4},{5;6})',2,1,[17,39]);
 a('=MMULT({1,2;3,4},MINVERSE({1,2;3,4}))',2,2,[1,0,0,1]);
 a('=MUNIT(3)',3,3,[1,0,0,0,1,0,0,0,1]);
 for(const [f,e]of [['=MINVERSE({1,2;2,4})','#NUM!'],['=MDETERM({1,2,3})','#VALUE!'],['=MMULT({1,2},{1,2})','#VALUE!'],['=MINVERSE({1,"x";0,1})','#VALUE!'],['=MUNIT(0)','#VALUE!'],['=MMULT({1,#N/A},{1;2})','#N/A']] as const)assert.deepEqual(r.evaluate(id,f).value,{kind:'error',value:e},f);
 assert.equal(r.evaluate(id,'=MUNIT(129)').state,'unsupported');
});
test('M52b FREQUENCY retains exact bin edges, overflow bucket, ignored text/blanks and shape',()=>{
 const d=fixture(),s=d.sheets[0]!,r=new WorkbookCalculator().calculate(d),id=s.id;
 for(const [f,v]of [['=FREQUENCY(H1:H6,I1:I3)',[3,1,1,1]],['=FREQUENCY({0,2,2,3,5,9,"x"},{2;4;6})',[3,1,1,1]],['=FREQUENCY(H1:H6,J1:J3)',[6]],['=FREQUENCY(J1:J5,I1:I3)',[0,0,0,0]]] as const){
  const a=r.evaluate(id,f).array;assert.equal(a?.rows,v.length);assert.equal(a?.columns,1);assert.deepEqual(a?.values,nums([...v]),f);
 }
 assert.equal(r.evaluate(id,'=FREQUENCY(H1:H6,{4;2})').state,'unsupported');
 assert.equal(r.evaluate(id,'=FREQUENCY(H1:H6,{2;2})').state,'unsupported');
});
test('M52b linear and log-linear regression, single/multiple predictors and predictions',()=>{
 const d=fixture(),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 function a(f:string,rows:number,columns:number,values:number[]){const x=r.evaluate(id,f).array;assert.equal(x?.rows,rows,f);assert.equal(x?.columns,columns,f);values.forEach((v,i)=>close(x?.values[i],v,f));}
 a('=LINEST(F1:F5)',1,2,[2,0]);
 a('=LINEST({3;5;7},{1;2;3},TRUE)',1,2,[2,1]);
 a('=LINEST({2;4;6},{1;2;3},FALSE)',1,2,[2,0]);
 a('=TREND({3;5;7},{1;2;3},{4;5})',2,1,[9,11]);
 a('=TREND({3,5,7},{1,2,3},{4,5})',1,2,[9,11]);
 a('=LOGEST(G1:G4)',1,2,[2,1]);
 a('=GROWTH(G1:G4,,{5;6})',2,1,[32,64]);
 // NumPy 1.24 least-squares and covariance oracle on independent fixture.
 a('=LINEST(A1:A6,B1:C6)',1,3,[2.4964788732394365,2.130281690140845,1.4647887323943662]);
 a('=TREND(A1:A6,B1:C6,D1:E2)',2,1,[26.362676056338028,23.5]);
 a('=LINEST(TRANSPOSE(A1:A6),TRANSPOSE(B1:C6))',1,3,[2.4964788732394365,2.130281690140845,1.4647887323943662]);
 a('=TREND(TRANSPOSE(A1:A6),TRANSPOSE(B1:C6),TRANSPOSE(D1:E2))',1,2,[26.362676056338028,23.5]);
 const stats=r.evaluate(id,'=LINEST(A1:A6,B1:C6,TRUE,TRUE)').array;
 assert.equal(stats?.rows,5);assert.equal(stats?.columns,3);
 const expected=[[0,2.4964788732394365],[1,2.130281690140845],[2,1.4647887323943662],[3,.22724229],[4,.14199938],[5,.36842497],[6,.9980312572380249],[7,.3737263189853603],[9,760.407563025211],[10,3],[12,212.4143192488263],[13,.4190140845070418]];
 for(const [i,v]of expected){if(i!>=3&&i!<=5){const actual:CellValue|undefined=stats?.values[i!];assert.equal(actual?.kind,'number');if(actual?.kind==='number')assert.ok(Math.abs(actual.value-v!)<1e-8);}else close(stats?.values[i!],v!,'LINEST stats '+i);}
 for(const i of [8,11,14])assert.deepEqual(stats?.values[i],{kind:'error',value:'#N/A'});
 assert.equal(r.evaluate(id,'=LINEST({1;2;3},{1,1;2,2;3,3})').state,'unsupported');
 assert.deepEqual(r.evaluate(id,'=GROWTH({0;2;3})').value,{kind:'error',value:'#NUM!'});
 assert.deepEqual(r.evaluate(id,'=LINEST({1;2;3},{1;2})').value,{kind:'error',value:'#REF!'});
});
test('M52b spill, nested dependent, blocked result and recalculation after matrix edits',()=>{
 const d=fixture(),s=d.sheets[0]!,id=s.id,calc=new WorkbookCalculator();
 s.cells['1:12']={value:fx('=MMULT({1,2;3,4},{5;6})')};s.cells['1:13']={value:fx('=SUM(L1#)')};s.cells['5:12']={value:fx('=FREQUENCY(H1:H6,I1:I3)')};
 let r=calc.calculate(d);assert.deepEqual(r.get(id,2,12).value,number(39));close(r.get(id,1,13).value,56,'spill dependency');
 assert.deepEqual(r.get(id,8,12).value,number(1));
 const changed=structuredClone(d);changed.sheets[0]!.cells['6:8']={value:number(1)};r=calc.calculate(changed);assert.deepEqual(r.get(id,5,12).value,number(4));assert.deepEqual(r.get(id,8,12).value,number(0));
 const blocked=structuredClone(changed);blocked.sheets[0]!.cells['2:12']={value:number(999)};r=calc.calculate(blocked);assert.deepEqual(r.get(id,1,12).value,{kind:'error',value:'#SPILL!'});
});
test('M52b native XLSX dynamic-array metadata, source-only cells and independent scalar XLS path',()=>{
 const d=fixture(),s=d.sheets[0]!,id=s.id;
 for(const [key,f]of [['1:12','=MDETERM({1,2;3,4})'],['3:12','=MINVERSE({1,2;3,4})'],['6:12','=MMULT({1,2;3,4},{5;6})'],['9:12','=MUNIT(2)'],['12:12','=FREQUENCY(H1:H6,I1:I3)'],['17:12','=LINEST(A1:A6,B1:C6)'],['20:12','=LOGEST(G1:G4)'],['23:12','=TREND(A1:A6,B1:C6,D1:E2)'],['26:12','=GROWTH(G1:G4,,{5;6})']] as const)s.cells[key]={value:fx(f)};
 const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId);
 assert.deepEqual(opened.document.sheets[0]!.cells,s.cells);
 const r=new WorkbookCalculator().calculate(opened.document);close(r.get(id,27,12).value,64,'reopened spill');
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 const old=createDocument('sheets','m52b-legacy'),sh=old.sheets[0]!;
 sh.cells['1:1']={value:number(1)};sh.cells['1:2']={value:number(2)};sh.cells['2:1']={value:number(3)};sh.cells['2:2']={value:number(4)};sh.cells['1:4']={value:fx('=MDETERM(A1:B2)')};
 const legacy=openLegacyXls(writeLegacyXls(old),old.documentId);assert.deepEqual(legacy.document.sheets[0]!.cells['1:4'].value,sh.cells['1:4'].value);
 close(new Map(legacy.cachedValues).get(sh.id+'!1:4'),-2,'BIFF8 determinant');
});
