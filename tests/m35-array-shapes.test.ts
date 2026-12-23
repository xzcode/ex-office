// SPDX-License-Identifier: MIT
// Integer arguments, rectangular arrays, and signed selections from Microsoft Support.
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {OfficeError} from '@office-ex/contracts';
import {WorkbookCalculator,formulaToXlsx,formulaFromXlsx} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
const f=(source:string)=>({value:{kind:'formula' as const,source}});
const n=(value:number)=>({value:{kind:'number' as const,value}});
function run(source:string,cells:Record<string,{value:CellValue}>={}){
 const doc=createDocument('sheets','m35-shapes'),s=doc.sheets[0]!;
 Object.assign(s.cells,cells,{'10:10':f(source)});
 return new WorkbookCalculator().calculate(doc).get(s.id,10,10);
}
function grid(source:string,expected:unknown[][],cells:Record<string,{value:CellValue}>={}){
 const result=run(source,cells),a=result.array;assert.ok(a,source+': '+JSON.stringify(result));
 assert.deepEqual(Array.from({length:a.rows},(_,r)=>a.values.slice(r*a.columns,(r+1)*a.columns).map(v=>v.kind==='blank'?null:v.value)),expected,source);
}
test('M35 signed TAKE and DROP preserve the axis omitted, order, and empty-array errors',()=>{
 grid('=TAKE({1,2,3;4,5,6;7,8,9},-2,2)',[[4,5],[7,8]]);
 grid('=TAKE({1,2;3,4},,1)',[[1],[3]]);
 grid('=DROP({1,2,3;4,5,6;7,8,9},1,-1)',[[4,5],[7,8]]);
 grid('=DROP({1,2;3,4},,-1)',[[1],[3]]);
 assert.deepEqual(run('=TAKE({1,2},0)').value,{kind:'error',value:'#CALC!'});
 assert.deepEqual(run('=DROP({1;2},2)').value,{kind:'error',value:'#CALC!'});
 assert.equal(run('=TAKE({1;2},1.5)').state,'unsupported');
 assert.equal(run('=DROP({1;2},0)').state,'unsupported');
});
test('M35 stacking pads mismatched axes with typed errors and preserves mixed types',()=>{
 grid('=HSTACK({1;2},{3,4})',[[1,3,4],[2,'#N/A','#N/A']]);
 grid('=VSTACK({1,2},{3;4})',[[1,2],[3,'#N/A'],[4,'#N/A']]);
 grid('=IFNA(VSTACK({1,2},{3}),0)',[[1,2],[3,0]]);
 grid('=HSTACK("x",TRUE,#REF!)',[['x',true,'#REF!']]);
});
test('M35 choose rows and columns support vector indices, repetition and negative positions',()=>{
 grid('=CHOOSECOLS({1,2,3;4,5,6},3,-3,3)',[[3,1,3],[6,4,6]]);
 grid('=CHOOSEROWS({1,2;3,4;5,6},{-1;1},2)',[[5,6],[1,2],[3,4]]);
 for(const source of ['=CHOOSECOLS({1,2},0)','=CHOOSEROWS({1;2},-3)'])assert.deepEqual(run(source).value,{kind:'error',value:'#VALUE!'});
});
test('M35 EXPAND and vector wrapping pad with default or explicit values',()=>{
 grid('=EXPAND({1,2;3,4},3,3,"-")',[[1,2,'-'],[3,4,'-'],['-','-','-']]);
 grid('=EXPAND({1,2},,3)',[[1,2,'#N/A']]);
 grid('=WRAPROWS({1,2,3,4,5},2,0)',[[1,2],[3,4],[5,0]]);
 grid('=WRAPCOLS({1;2;3;4;5},2)',[[1,3,5],[2,4,'#N/A']]);
 grid('=WRAPROWS({1;2},4)',[[1,2]]);
 assert.deepEqual(run('=EXPAND({1,2},1,1)').value,{kind:'error',value:'#VALUE!'});
 assert.deepEqual(run('=WRAPCOLS({1;2},0)').value,{kind:'error',value:'#NUM!'});
 assert.deepEqual(run('=WRAPROWS({1,2;3,4},2)').value,{kind:'error',value:'#VALUE!'});
});
test('M35 TOROW/TOCOL honor traversal direction, errors, blank versus empty string and zero',()=>{
 const cells={'1:1':n(1),'1:2':n(0),'2:1':{value:{kind:'string' as const,value:''}},'3:1':{value:{kind:'error' as const,value:'#N/A' as const}},'3:2':n(3)};
 grid('=TOROW(A1:B3,3)',[[1,0,'',3]],cells);
 grid('=TOCOL(A1:B3,1,TRUE)',[[1],[''],['#N/A'],[0],[3]],cells);
 grid('=TOROW({1,2;3,4},0,TRUE)',[[1,3,2,4]]);
 grid('=TOCOL(A1:B3)',[[1],[0],[''],[0],['#N/A'],[3]],cells);
 assert.deepEqual(run('=TOROW(A1:A2,1)').value,{kind:'error',value:'#CALC!'});
});
test('M35 shape operations compose and are budgeted',()=>{
 grid('=CHOOSECOLS(VSTACK(SEQUENCE(2,2),{5,6}),2)',[[2],[4],[6]]);
 const d=createDocument('sheets','m35-limit');d.sheets[0]!.cells['1:1']=f('=EXPAND(1,100,100)');
 assert.throws(()=>new WorkbookCalculator().calculate(d,{maxArrayCells:100}),e=>e instanceof OfficeError&&e.code==='limit');
});
test('M35 new formula call tokens and derived caches survive native XLSX save/reopen',()=>{
 const doc=createDocument('sheets','m35-native'),s=doc.sheets[0]!;s.cells['1:1']=f('=TAKE(VSTACK({1,2},{3,4}),-1)');s.cells['3:1']=f('=WRAPROWS(SEQUENCE(3),2,0)');
 const bytes=writeSheetsXlsx(doc),xml=new TextDecoder().decode(openOpc(bytes).parts.get('xl/worksheets/sheet1.xml'));
 assert.match(xml,/_xlfn.TAKE\(_xlfn.VSTACK\(/);
 const reopened=openSheetsXlsx(bytes,doc.documentId);assert.equal(reopened.document.sheets[0]!.cells['1:1']?.value.kind,'formula');
 assert.deepEqual(reopened.document.sheets[0]!.cells['1:1'],s.cells['1:1']);assert.equal(reopened.document.sheets[0]!.cells['1:2'],undefined);
 assert.deepEqual(new Map(reopened.cachedValues).get('sheet-1!1:2'),{kind:'number',value:4});
 assert.deepEqual(saveSheetsXlsx(bytes,reopened.document),bytes);
 assert.equal(formulaFromXlsx(formulaToXlsx('=TOCOL({1,2})')),'=TOCOL({1,2})');
 assert.throws(()=>writeLegacyXls(doc),{code:'unsupported'});
});
test('M35 ordinary lookup scalar formulas remain ordinary in XLSX and BIFF8',()=>{
 const doc=createDocument('sheets','m35-scalars'),s=doc.sheets[0]!;
 Object.assign(s.cells,{'1:1':n(1),'2:1':n(2),'1:2':n(10),'2:2':n(20),
  '1:4':f('=VLOOKUP(2,A1:B2,2,FALSE)'),'2:4':f('=INDEX(B1:B2,MATCH(2,A1:A2,0))'),'3:4':f('=HLOOKUP(1,A1:B2,2,FALSE)')});
 const bytes=writeSheetsXlsx(doc),xml=new TextDecoder().decode(openOpc(bytes).parts.get('xl/worksheets/sheet1.xml'));
 assert.doesNotMatch(xml,/<f t="array"/);assert.equal(openOpc(bytes).parts.has('xl/metadata.xml'),false);
 const legacy=openLegacyXls(writeLegacyXls(doc),doc.documentId);
 assert.deepEqual(new Map(legacy.cachedValues).get('sheet-1!1:4'),{kind:'number',value:20});
 assert.deepEqual(new Map(legacy.cachedValues).get('sheet-1!2:4'),{kind:'number',value:20});
});
