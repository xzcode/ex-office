// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,formulaFunctionInfo,functionArgumentFields,formulaFromXlsx,formulaToXlsx} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
const num=(value:number):CellValue=>({kind:'number',value});
const fx=(source:string):CellValue=>({kind:'formula',source});
const options=(samples:number[],at=new Date(2024,0,1,12,30,0,0).getTime())=>({wallClock:()=>at,random:()=>{const x=samples.shift();assert.notEqual(x,undefined,'unexpected random draw');return x!;}});
test('M49 clock snapshots, both date systems and scalar dependencies',()=>{
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','clock'+system);d.dateSystem=system;const s=d.sheets[0]!;
  for(const [key,source] of [['1:1','=TODAY()'],['2:1','=NOW()'],['3:1','=NOW()-A2'],['4:1','=A1+1'],['5:1','=1+2']] as const)s.cells[key]={value:fx(source)};
  const calc=new WorkbookCalculator();let calls=0;const serial=45292-(system==='1904'?1462:0);
  const at=new Date(2024,0,1,12,30,0,0).getTime(),next=new Date(2024,0,2,6,0,0,0).getTime();
  const first=calc.calculate(d,{wallClock:()=>{calls++;return at;}});
  assert.equal(calls,1);assert.deepEqual(first.get(s.id,1,1).value,num(serial));assert.deepEqual(first.get(s.id,2,1).value,num(serial+12.5/24));assert.deepEqual(first.get(s.id,3,1).value,num(0));assert.deepEqual(first.get(s.id,4,1).value,num(serial+1));
  const second=calc.calculate(d,{wallClock:()=>next});assert.deepEqual(second.get(s.id,1,1).value,num(serial+1));assert.deepEqual(second.get(s.id,2,1).value,num(serial+1.25));assert.deepEqual(second.get(s.id,4,1).value,num(serial+2));assert.equal(second.computedCells,4);assert.deepEqual(second.get(s.id,5,1).value,num(3));
  assert.deepEqual(first.evaluate(s.id,'=NOW()').value,num(serial+12.5/24));assert.equal(calls,1);
 }
});
test('M49 random draws are independent per call and recalculate only affected scalar graph',()=>{
 const d=createDocument('sheets','random'),s=d.sheets[0]!;
 for(const [key,source]of [['1:1','=RAND()'],['2:1','=RAND()+RAND()'],['3:1','=RANDBETWEEN(-2,2)'],['4:1','=A1*10'],['5:1','=42']] as const)s.cells[key]={value:fx(source)};
 const calc=new WorkbookCalculator(),r=calc.calculate(d,options([0.1,0.2,0.3,0.99]));
 for(const [row,value]of [[1,.1],[2,.5],[3,2],[4,1],[5,42]])assert.deepEqual(r.get(s.id,row!,1).value,num(value!));
 const next=calc.calculate(d,options([0.4,0.5,0.6,0]));assert.equal(next.computedCells,4);
 assert.deepEqual(next.get(s.id,1,1).value,num(.4));assert.deepEqual(next.get(s.id,2,1).value,num(1.1));assert.deepEqual(next.get(s.id,3,1).value,num(-2));assert.deepEqual(next.get(s.id,4,1).value,num(4));
});
test('M49 spill stabilization reuses each random sample including repeated LAMBDA invocations',()=>{
 const d=createDocument('sheets','spill-random'),s=d.sheets[0]!;
 s.cells['1:1']={value:fx('=MAP(SEQUENCE(3),LAMBDA(x,x+RAND()))')};
 s.cells['1:3']={value:fx('=SUM(A1#)')};s.cells['1:5']={value:fx('=RAND()')};
 const draws=[.1,.2,.3,.4];const r=new WorkbookCalculator().calculate(d,options(draws));
 assert.equal(draws.length,0);assert.deepEqual(r.get(s.id,1,1).array?.values,[1.1,2.2,3.3].map(num));
 assert.deepEqual(r.get(s.id,1,3).value,num(6.6));assert.deepEqual(r.get(s.id,1,5).value,num(.4));
});
test('M49 volatile named formulas, lazy branches, arity and invalid ranges',()=>{
 const d=createDocument('sheets','named-clock'),s=d.sheets[0]!;d.definedNames=[{name:'RandomValue',source:'=RAND()'}];
 s.cells['1:1']={value:fx('=RandomValue')};s.cells['2:1']={value:fx('=IF(FALSE,RAND(),1)')};
 const calc=new WorkbookCalculator(),r=calc.calculate(d,options([.25]));assert.deepEqual(r.get(s.id,1,1).value,num(.25));assert.deepEqual(r.get(s.id,2,1).value,num(1));
 assert.deepEqual(calc.calculate(d,options([.75])).get(s.id,1,1).value,num(.75));
 for(const source of ['=NOW(1)','=TODAY(1)','=RAND(1)','=RANDBETWEEN(1)'])assert.deepEqual(r.evaluate(s.id,source).value,{kind:'error',value:'#VALUE!'});
 assert.deepEqual(r.evaluate(s.id,'=RANDBETWEEN(3,2)').value,{kind:'error',value:'#NUM!'});
 assert.deepEqual(r.evaluate(s.id,'=RANDBETWEEN(1/0,2)').value,{kind:'error',value:'#DIV/0!'});
});
test('M49 volatile functions in native XLSX save/reopen and function arguments',()=>{
 const d=createDocument('sheets','volatile-xlsx'),s=d.sheets[0]!;
 const sources=['=NOW()','=TODAY()','=RAND()','=RANDBETWEEN(1,4)','=A2+1'];
 sources.forEach((source,i)=>s.cells[(i+1)+':1']={value:fx(source)});
 const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId),cache=new Map(opened.cachedValues);
 assert.deepEqual(opened.document.sheets[0]!.cells,s.cells);
 const values=sources.map((_,i)=>cache.get(s.id+'!'+(i+1)+':1'));
 assert.ok(values.every(v=>v?.kind==='number'));const n=values.map(v=>v!.kind==='number'?v!.value:NaN);
 assert.ok(n[0]!>=n[1]!&&n[0]!<n[1]!+1);assert.equal(n[1],Math.floor(n[1]!));assert.ok(n[2]!>=0&&n[2]!<1);assert.ok(Number.isInteger(n[3])&&n[3]!>=1&&n[3]!<=4);assert.equal(n[4],n[1]!+1);
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 for(const name of ['NOW','TODAY','RAND','RANDBETWEEN'])assert.ok(formulaFunctionInfo(name));
 assert.deepEqual(functionArgumentFields('RANDBETWEEN',2).map(f=>[f.name,f.kind]),[['bottom','number'],['top','number']]);
 for(const source of sources)assert.equal(formulaFromXlsx(formulaToXlsx(source)),source);
});
