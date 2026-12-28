// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,BIFF8_FUNCTION_IDS,formulaToXlsx,formulaFromXlsx,formulaFunctionInfo,createCalculationUpdate,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {M52_UTILITY_FUNCTIONS} from '../packages/sheets/src/m52-utility-catalog.js';
const num=(value:number)=>({kind:'number' as const,value});
const str=(value:string)=>({kind:'string' as const,value});
const fx=(source:string):CellValue=>({kind:'formula',source});
function fixture(){
 const d=createDocument('sheets','m52-utility'),s=d.sheets[0]!;
 for(let i=1;i<=5;i++)s.cells[i+':1']={value:num(i)};
 s.cells['1:2']={value:str('Group')};for(const [i,v]of ['yes','no','yes','no','yes'].entries())s.cells[(i+2)+':2']={value:str(v)};
 s.cells['6:1']={value:num(6)};
 s.cells['7:1']={value:fx('=SUBTOTAL(9,A1:A5)')};
 s.cells['8:1']={value:{kind:'error',value:'#DIV/0!'}};
 s.cells['9:1']={value:fx('=AGGREGATE(9,4,A1:A5)')};
 s.rows['3']={hidden:true};
 return d;
}
function check(actual:CellValue|undefined,expected:number,source:string){assert.equal(actual?.kind,'number',source+' '+JSON.stringify(actual));if(actual?.kind==='number')assert.ok(Math.abs(actual.value-expected)<1e-10,source+' '+actual.value+' != '+expected);}
test('M52d 5 real registry names, native BIFF8 and formula exchange',()=>{
 assert.equal(availableFormulaFunctions().length,449);assert.equal(Object.keys(BIFF8_FUNCTION_IDS).length,217);
 for(const f of M52_UTILITY_FUNCTIONS){assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
 assert.equal(formulaFunctionInfo('TEXTSPLIT')?.scope,'dynamic-array');
});
test('M52d SUBTOTAL includes/excludes manually hidden rows, nested subtotals and error values',()=>{
 const d=fixture(),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 for(const [code,expected]of [[1,3],[2,5],[3,5],[4,5],[5,1],[6,120],[7,Math.sqrt(2.5)],[8,Math.sqrt(2)],[9,15],[10,2.5],[11,2]]){
  check(r.evaluate(id,'=SUBTOTAL('+code+',A1:A5)').value,expected!,'SUBTOTAL '+code);
 }
 check(r.evaluate(id,'=SUBTOTAL(109,A1:A5)').value,12,'manual hidden');
 check(r.evaluate(id,'=SUBTOTAL(9,A1:A7)').value,21,'nested ignored');
 check(r.evaluate(id,'=SUBTOTAL(109,A1:A7)').value,18,'hidden and nested');
 assert.deepEqual(r.evaluate(id,'=SUBTOTAL(9,A1:A8)').value,{kind:'error',value:'#DIV/0!'});
 check(r.evaluate(id,'=SUBTOTAL(2,A1:A8)').value,6,'COUNT ignores errors');
 check(r.evaluate(id,'=SUBTOTAL(3,A1:A8)').value,7,'COUNTA counts errors');
 assert.deepEqual(r.evaluate(id,'=SUBTOTAL(0,A1:A5)').value,{kind:'error',value:'#VALUE!'});
});
test('M52d AGGREGATE options and all nineteen statistical operation codes',()=>{
 const d=fixture(),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 for(const [code,expected]of [[1,3],[2,5],[3,5],[4,5],[5,1],[6,120],[7,Math.sqrt(2.5)],[8,Math.sqrt(2)],[9,15],[10,2.5],[11,2],[12,3]]){
  check(r.evaluate(id,'=AGGREGATE('+code+',4,A1:A5)').value,expected!,'AGGREGATE '+code);
 }
 for(const [source,expected]of [
 ['=AGGREGATE(9,0,A1:A7)',21],['=AGGREGATE(9,1,A1:A7)',18],
 ['=AGGREGATE(9,2,A1:A9)',21],['=AGGREGATE(9,3,A1:A9)',18],
 ['=AGGREGATE(9,4,A1:A7)',36],['=AGGREGATE(9,5,A1:A7)',33],
 ['=AGGREGATE(9,6,A1:A9)',51],['=AGGREGATE(9,7,A1:A9)',48],
 ['=AGGREGATE(13,4,{1,2,2,3})',2],['=AGGREGATE(14,4,A1:A5,2)',4],
 ['=AGGREGATE(15,4,A1:A5,2)',2],['=AGGREGATE(16,4,A1:A5,0.25)',2],
 ['=AGGREGATE(17,4,A1:A5,3)',4],['=AGGREGATE(18,4,A1:A5,0.25)',1.5],
 ['=AGGREGATE(19,4,A1:A5,3)',4.5],['=AGGREGATE(14,6,{1,#N/A,4},1)',4]
 ] as const)check(r.evaluate(id,source).value,expected,source);
 assert.deepEqual(r.evaluate(id,'=AGGREGATE(15,6,A1:A5)').value,{kind:'error',value:'#VALUE!'});
 assert.deepEqual(r.evaluate(id,'=AGGREGATE(9,8,A1:A5)').value,{kind:'error',value:'#VALUE!'});
});
test('M52d native filter criteria outside aggregate ranges invalidate calculation and worker transport',()=>{
 const d=fixture(),s=d.sheets[0]!,id=s.id;
 s.cells['1:3']={value:fx('=SUBTOTAL(9,A2:A6)')};
 s.cells['2:3']={value:fx('=AGGREGATE(9,3,A2:A6)')};
 s.cells['3:3']={value:fx('=C1+C2')};
 const initial=new WorkbookCalculator().calculate(d);check(initial.get(id,1,3).value,20,'unfiltered');
 // Native source filter is independent of the manually hidden row. Model
 // requires no overlap of manual hidden and active native filter range.
 delete s.rows['3'];
 s.autoFilter={range:{row:1,column:1,rowCount:6,columnCount:2},criteria:[{column:2,operator:'equal',value:'yes'}]};
 let v=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,0)));
 const calc=new WorkbookCalculator();let r=calc.calculate(v.document);
 check(r.get(id,1,3).value,12,'filtered rows');check(r.get(id,2,3).value,12,'filtered aggregate');check(r.get(id,3,3).value,24,'dependent');
 const edited=structuredClone(d);edited.sheets[0]!.cells['3:2']={value:str('yes')};
 const update=createCalculationUpdate({revision:0,document:d},edited,1);assert.equal(update.kind,'delta');
 v=applyCalculationUpdate(v,update);r=calc.calculate(v.document);
 check(r.get(id,1,3).value,15,'filter key changed');check(r.get(id,3,3).value,30,'dependent after filter key changed');
 const cleared=structuredClone(edited);delete cleared.sheets[0]!.autoFilter;cleared.sheets[0]!.rows['3']={hidden:true};
 const full=createCalculationUpdate({revision:1,document:edited},cleared,2);assert.equal(full.kind,'full');
 v=applyCalculationUpdate(v,full);r=calc.calculate(v.document);
 check(r.get(id,1,3).value,20,'clear filter, include hidden');check(r.get(id,2,3).value,17,'ignore hidden');
 const guarded=structuredClone(d);guarded.sheets[0]!.cells['2:2']={value:fx('="yes"')};
 assert.equal(new WorkbookCalculator().calculate(guarded).get(id,1,3).state,'unsupported');
});
test('M52d LOOKUP sorted vectors, two-dimensional arrays, and explicit unsupported boundaries',()=>{
 const d=fixture(),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 check(r.evaluate(id,'=LOOKUP(3.5,A1:A5)').value,3,'numeric approximate');
 assert.deepEqual(r.evaluate(id,'=LOOKUP(2.5,{1;2;3},{"a";"b";"c"})').value,str('b'));
 assert.deepEqual(r.evaluate(id,'=LOOKUP(2,{1,2,3;"a","b","c"})').value,str('b'));
 assert.deepEqual(r.evaluate(id,'=LOOKUP(2,{1,"a";2,"b";3,"c"})').value,str('b'));
 assert.deepEqual(r.evaluate(id,'=LOOKUP("B",{"a";"b";"c"},{1;2;3})').value,num(2));
 assert.deepEqual(r.evaluate(id,'=LOOKUP(0,A1:A5)').value,{kind:'error',value:'#N/A'});
 assert.equal(r.evaluate(id,'=LOOKUP(3,{2;1;3})').state,'unsupported');
});
test('M52d TEXTSPLIT rectangular spills and padding, delimiters, case and DOLLAR canonical text',()=>{
 const d=fixture(),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 const arr=(f:string,rows:number,columns:number,values:CellValue[])=>{const a=r.evaluate(id,f).array;assert.equal(a?.rows,rows,f);assert.equal(a?.columns,columns,f);assert.deepEqual(a?.values,values,f);};
 arr('=TEXTSPLIT("a,b;c,d",",",";")',2,2,['a','b','c','d'].map(str));
 arr('=TEXTSPLIT("a,b;c",",",";")',2,2,[str('a'),str('b'),str('c'),{kind:'error',value:'#N/A'}]);
 arr('=TEXTSPLIT("a,,b;c",",",";",TRUE,0,"-")',2,2,['a','b','c','-'].map(str));
 arr('=TEXTSPLIT("aXbxc","x",,FALSE,1)',1,3,['a','b','c'].map(str));
 arr('=TEXTSPLIT("a,b.c",{",","."})',1,3,['a','b','c'].map(str));
 arr('=TEXTSPLIT("a;b;c",,";")',3,1,['a','b','c'].map(str));
 arr('=TEXTSPLIT("a,,b",",")',1,3,['a','','b'].map(str));
 assert.deepEqual(r.evaluate(id,'=DOLLAR(1234.567,2)').value,str('$1,234.57'));
 assert.deepEqual(r.evaluate(id,'=DOLLAR(-1234.567,2)').value,str('($1,234.57)'));
 assert.deepEqual(r.evaluate(id,'=DOLLAR(1234.567,-2)').value,str('$1,200'));
 assert.equal(r.evaluate(id,'=TEXTSPLIT("abc",{"a","ab"})').state,'unsupported');
});
test('M52d native XLSX source/cache and dynamic spill; native SUBTOTAL/DOLLAR BIFF8',()=>{
 const d=fixture(),s=d.sheets[0]!,id=s.id;
 const formulas={'1:5':'=SUBTOTAL(109,A1:A5)','2:5':'=AGGREGATE(9,3,A1:A9)','3:5':'=LOOKUP(3.5,A1:A5)','4:5':'=TEXTSPLIT("a,b;c,d",",",";")','7:5':'=DOLLAR(1234.567)'};
 for(const [key,source]of Object.entries(formulas))s.cells[key]={value:fx(source)};
 const bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId),cache=new Map(o.cachedValues);
 for(const [key,source]of Object.entries(formulas))assert.deepEqual(o.document.sheets[0]!.cells[key].value,fx(source));
 check(cache.get(id+'!1:5'),12,'subtotal cache');assert.equal(o.document.sheets[0]!.cells['5:6'],undefined);
 assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 const old=createDocument('sheets','utility-xls'),sh=old.sheets[0]!;
 for(let i=1;i<=3;i++)sh.cells[i+':1']={value:num(i)};
 sh.cells['1:2']={value:fx('=SUBTOTAL(9,A1:A3)')};sh.cells['2:2']={value:fx('=DOLLAR(1234.567,2)')};
 const reopened=openLegacyXls(writeLegacyXls(old),old.documentId),legacy=new Map(reopened.cachedValues);
 check(legacy.get(sh.id+'!1:2'),6,'legacy subtotal');assert.deepEqual(legacy.get(sh.id+'!2:2'),str('$1,234.57'));
});

test('M52d catalog expansion preserves imported non-callable Subtotal names and distinct builtin calls',()=>{
 const d=createDocument('sheets','subtotal-name'),s=d.sheets[0]!;s.name='Data';
 s.cells['1:1']={value:num(2)};s.cells['2:1']={value:num(3)};
 d.definedNames=[{name:'Amounts',source:'=Data!$A$1:$A$2'},{name:'Subtotal',source:'=SUM(Amounts)'}];
 s.cells['1:2']={value:fx('=Subtotal')};s.cells['2:2']={value:fx('=SUBTOTAL(9,A1:A2)')};
 const result=new WorkbookCalculator().calculate(d);
 check(result.get(s.id,1,2).value,5,'bare defined name');check(result.get(s.id,2,2).value,5,'builtin call');
 const reopened=openSheetsXlsx(writeSheetsXlsx(d),d.documentId).document;
 assert.deepEqual(reopened.definedNames,d.definedNames);
 const after=new WorkbookCalculator().calculate(reopened);
 check(after.get(s.id,1,2).value,5,'reopened defined name');check(after.get(s.id,2,2).value,5,'reopened builtin');
 const ambiguous=structuredClone(d);ambiguous.definedNames![1]!.source='=LAMBDA(x,x+1)';
 assert.throws(()=>new WorkbookCalculator().calculate(ambiguous),/ambiguous defined name/i);
});
