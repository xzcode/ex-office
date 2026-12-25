// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,functionArgumentFields,formulaToXlsx,formulaFromXlsx} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
const num=(value:number):CellValue=>({kind:'number',value});
const str=(value:string):CellValue=>({kind:'string',value});
const fx=(source:string):CellValue=>({kind:'formula',source});
function fixture(){
 const d=createDocument('sheets','m49'),s=d.sheets[0]!;s.name='Data';
 for(let i=1;i<=4;i++)s.cells[i+':1']={value:num(i*10)};
 s.cells['1:2']={value:str('A2')};
 s.cells['1:3']={value:fx('=INDIRECT(B1)')};
 s.cells['2:3']={value:fx('=C1+1')};
 s.cells['3:3']={value:fx('=SUM(OFFSET(A1,1,0,3,1))')};
 s.cells['4:3']={value:fx('=OFFSET(A1,2,0)')};
 d.sheets.push({id:'sheet-other',name:"Other Sheet",cells:{'1:1':{value:num(99)}},rows:{},columns:{},merges:[]});
 return d;
}
test('M49 dynamic target, dependent and offset recalculate after address and target change',()=>{
 const d=fixture(),id=d.sheets[0]!.id,calc=new WorkbookCalculator();
 let r=calc.calculate(d);for(const [row,v]of [[1,20],[2,21],[3,90],[4,30]])assert.deepEqual(r.get(id,row!,3).value,num(v!));
 const d2=structuredClone(d);d2.sheets[0]!.cells['1:2']={value:str('A4')};r=calc.calculate(d2);
 assert.deepEqual(r.get(id,1,3).value,num(40));assert.deepEqual(r.get(id,2,3).value,num(41));
 const d3=structuredClone(d2);d3.sheets[0]!.cells['4:1']={value:num(100)};r=calc.calculate(d3);
 assert.deepEqual(r.get(id,1,3).value,num(100));assert.deepEqual(r.get(id,2,3).value,num(101));assert.deepEqual(r.get(id,3,3).value,num(150));
 assert.ok(calc.calculate(d3).computedCells>0,'recalculation on unchanged snapshot');
});
test('M49 local sheet references, nesting, reference metadata and array results',()=>{
 const d=fixture(),s=d.sheets[0]!,calc=new WorkbookCalculator(),r=calc.calculate(d);
 for(const [source,value]of [
  ['=INDIRECT("\'Other Sheet\'!$A$1")',num(99)],
  ['=SUM(INDIRECT("A1:A4"))',num(100)],
  ['=OFFSET(INDIRECT("A1"),2,0)+1',num(31)],
  ['=ROWS(OFFSET(A1,1,0,3,1))',num(3)],
  ['=ISREF(INDIRECT("A1"))',{kind:'boolean',value:true}],
  ['=INDIRECT("A1")+1',num(11)],
  ['=SUM(INDIRECT("A1:A2"))+1',num(31)]
 ] as const)assert.deepEqual(r.evaluate(s.id,source).value,value,source);
 assert.deepEqual(r.evaluate(s.id,'=INDIRECT("A1:A3")').array?.values,[10,20,30].map(num));
});
test('M49 rejects invalid, external and executable text; detects runtime circular references',()=>{
 const d=fixture(),s=d.sheets[0]!;s.cells['1:5']={value:fx('=INDIRECT("E1")')};
 const calc=new WorkbookCalculator(),r=calc.calculate(d);
 assert.equal(r.get(s.id,1,5).reason,'cycle');
 for(const source of ['=INDIRECT("XFE1")','=INDIRECT("SUM(A1)")','=INDIRECT("[outside.xlsx]Sheet1!A1")','=OFFSET(A1,-1,0)','=OFFSET(A1,0,-1)'])assert.deepEqual(r.evaluate(s.id,source).value,{kind:'error',value:'#REF!'},source);
 assert.deepEqual(r.evaluate(s.id,'=INDIRECT("R1C1",FALSE)').value,num(10));
 assert.deepEqual(r.evaluate(s.id,'=OFFSET(A1,0,0,0,1)').value,{kind:'error',value:'#VALUE!'});
});
test('M49 registered in function picker and canonical formula exchange',()=>{
 assert.equal(availableFormulaFunctions().length,373);
 assert.deepEqual(functionArgumentFields('OFFSET',5).map(f=>f.name),['reference','rows','cols','height','width']);
 for(const source of ['=INDIRECT("A1")','=SUM(OFFSET(A1,1,0,2,1))'])assert.equal(formulaFromXlsx(formulaToXlsx(source)),source);
});

test('M49 XLSX dynamic reference formulas and calculated caches roundtrip',()=>{
 const d=fixture(),s=d.sheets[0]!;
 const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId),cache=new Map(opened.cachedValues);
 assert.deepEqual(opened.document.sheets[0]!.cells,s.cells);
 for(const [row,v]of [[1,20],[2,21],[3,90],[4,30]])assert.deepEqual(cache.get(s.id+'!'+row+':3'),num(v!));
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 const changed=structuredClone(opened.document);changed.sheets[0]!.cells['1:2']={value:str('A4')};
 const reopened=openSheetsXlsx(saveSheetsXlsx(bytes,changed),d.documentId);
 assert.deepEqual(new Map(reopened.cachedValues).get(s.id+'!1:3'),num(40));
 assert.deepEqual(new Map(reopened.cachedValues).get(s.id+'!2:3'),num(41));
});
test('M49 dynamic references in existing static names recalculate on unchanged snapshots',()=>{
 const d=fixture(),s=d.sheets[0]!;
 d.definedNames=[{name:'Target',source:'=INDIRECT("Data!A2")'}];
 s.cells['1:3']={value:fx('=Target')};delete s.cells['3:3'];delete s.cells['4:3'];
 const calc=new WorkbookCalculator();assert.deepEqual(calc.calculate(d).get(s.id,1,3).value,num(20));
 assert.ok(calc.calculate(d).computedCells>0);
});

test('M49 bounded absolute, mixed and relative R1C1 coordinates',()=>{
 const d=fixture(),s=d.sheets[0]!,calc=new WorkbookCalculator();
 s.cells['3:5']={value:fx('=INDIRECT("R[-2]C1",FALSE)')};
 s.cells['4:5']={value:fx('=INDIRECT("R[-2]C[-4]",FALSE)')};
 s.cells['5:5']={value:fx('=SUM(INDIRECT("R1C1:R[-1]C1",FALSE))')};
 const r=calc.calculate(d);
 assert.deepEqual(r.get(s.id,3,5).value,num(10));
 assert.deepEqual(r.get(s.id,4,5).value,num(20));
 assert.deepEqual(r.get(s.id,5,5).value,num(100));
 assert.deepEqual(r.evaluate(s.id,'=INDIRECT("\'Other Sheet\'!R1C1",FALSE)').value,num(99));
 assert.deepEqual(r.evaluate(s.id,'=INDIRECT("R[-1]C[-1]",FALSE)',{row:3,column:2}).value,num(20));
 for(const source of ['=INDIRECT("R0C1",FALSE)','=INDIRECT("R1048577C1",FALSE)','=INDIRECT("R1C16385",FALSE)','=INDIRECT("R[-3]C1",FALSE)','=INDIRECT("[external]Sheet1!R1C1",FALSE)'])assert.deepEqual(r.evaluate(s.id,source,{row:2,column:2}).value,{kind:'error',value:'#REF!'},source);
});
