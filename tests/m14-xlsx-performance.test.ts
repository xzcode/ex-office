// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,patchCommand,previewModelPatch,validateDocument,assertPlainData,cloneData} from '@office-ex/core';
import {setCells,createCalculationUpdate,applyCalculationUpdate,WorkbookCalculator} from '@office-ex/sheets';
import {openOpc,openSheetsXlsx,prepareOpcInspection,writeSheetsXlsx} from '@office-ex/ooxml';
import {takeInspectedWorksheet} from '../packages/ooxml/src/opc.js';

const numeric=(value:number)=>({value:{kind:'number' as const,value}});
const path=['sheets',0,'cells','1:1'];
function fixture(){
 const d=createDocument('sheets','m14-workbook');const sheet=d.sheets[0]!;
 for(let row=1;row<=2000;row++)for(let col=1;col<=5;col++)sheet.cells[row+':'+col]=numeric(row*10+col);
 sheet.cells['1:2']={value:{kind:'formula',source:'=A1+1'}};
 return d;
}
test('M14 private worksheet inspection handoff is exact-byte checked, pinned, single-use and releasable',()=>{
 const bytes=writeSheetsXlsx(fixture()),scope=prepareOpcInspection(bytes);
 try{
  const opc=openOpc(bytes,scope.options),name=[...opc.contentTypes].find(([,t])=>t.endsWith('.worksheet+xml'))![0];
  assert.ok(opc.parts.get(name)!.byteLength>=256*1024);
  assert.equal(takeInspectedWorksheet(opc,name,{}),undefined);
  const document=takeInspectedWorksheet(opc,name,scope.options);assert.equal(document?.documentElement?.localName,'worksheet');
  assert.equal(takeInspectedWorksheet(opc,name,scope.options),undefined);
  document!.documentElement!.setAttribute('changed','yes');
  const reopened=openSheetsXlsx(bytes,'reopened');assert.equal(reopened.document.sheets[0]!.cells['1:1']!.value.kind,'number');
 }finally{scope.release();}
 const other=prepareOpcInspection(bytes),opc=openOpc(bytes,other.options),name=[...opc.contentTypes].find(([,t])=>t.endsWith('.worksheet+xml'))![0];
 opc.parts.get(name)![0]^=1;
 assert.throws(()=>takeInspectedWorksheet(opc,name,other.options),{code:'conflict'});
 other.release();
 const released=prepareOpcInspection(bytes),releasedOpc=openOpc(bytes,released.options);released.release();
 assert.equal(takeInspectedWorksheet(releasedOpc,name,released.options),undefined);
 const controller=new AbortController(),aborted=prepareOpcInspection(bytes,{signal:controller.signal}),abortedOpc=openOpc(bytes,aborted.options);controller.abort();
 assert.throws(()=>takeInspectedWorksheet(abortedOpc,name,aborted.options),{code:'cancelled'});aborted.release();
});
test('M14 scoped semantic import equals normal import, retaining every occupied cell and formula',()=>{
 const bytes=writeSheetsXlsx(fixture()),scope=prepareOpcInspection(bytes);
 try{
  const direct=openSheetsXlsx(bytes,'roundtrip','Roundtrip');
  const scoped=openSheetsXlsx(bytes,'roundtrip','Roundtrip',scope.options);
  assert.deepEqual(scoped.document,direct.document);assert.deepEqual(scoped.cachedValues,direct.cachedValues);
 }finally{scope.release();}
});
test('M14 session copy detaches all caller data and freezes nested nodes',()=>{
 const d=fixture(),s=new DocumentSession(d);
 const old=s.snapshot().document;assert.equal(old.kind,'sheets');
 d.sheets[0]!.cells['1:1']=numeric(99);
 assert.deepEqual(old.sheets[0]!.cells['1:1'],numeric(11));
 assert.ok(Object.isFrozen(old)&&Object.isFrozen(old.sheets)&&Object.isFrozen(old.sheets[0]!.cells)&&Object.isFrozen(old.sheets[0]!.cells['1:1']!.value));
 const bad=fixture();Object.defineProperty(bad.sheets[0]!.cells['1:1']!,'hidden',{value:1,enumerable:false});
 assert.throws(()=>new DocumentSession(bad),{code:'invalid'});
 const symbol=fixture();Object.defineProperty(symbol.sheets[0]!.cells['1:1']!,Symbol('hidden'),{value:1});
 assert.throws(()=>new DocumentSession(symbol),{code:'invalid'});
});
test('M14 finite numeric edit proof matches full validation and preserves undo, redo and snapshot identities',()=>{
 const d=fixture(),s=new DocumentSession(d),before=s.snapshot(),command=setCells(before,d.sheets[0]!.id,[{row:1,column:1,cell:numeric(77)}]);
 const preview=previewModelPatch(before,command);
 s.execute(command);
 const after=s.snapshot();assert.deepEqual(after.document,preview.document);validateDocument(after.document);
 assert.equal(after.document.kind,'sheets');assert.equal(before.document.kind,'sheets');
 assert.equal(after.document.sheets[0]!.cells['2000:5'],before.document.sheets[0]!.cells['2000:5']);
 assert.ok(Object.isFrozen(after.document.sheets[0]!.cells));
 assert.ok(Object.isFrozen(after.document.sheets[0]!.cells['1:1']!.value));
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
 s.redo();assert.deepEqual(s.snapshot().document,after.document);
 const cancel=s.snapshot(),cmd=patchCommand(cancel,'SHT-02',[{op:'set',path,value:numeric(9)},{op:'set',path,value:numeric(77)}]);
 assert.equal(s.execute(cmd).changed,false);assert.equal(s.snapshot().revision,cancel.revision);
 // An invalid edit alongside a valid numeric substitution must not bypass
 // structural validation, and must not partially commit.
 const invalid=s.snapshot();
 assert.throws(()=>s.execute(patchCommand(invalid,'SHT-02',[{op:'set',path,value:numeric(5)},{op:'set',path:['sheets',0,'cells','0:1'],value:numeric(10)}])),{code:'invalid'});
 assert.equal(s.snapshot().document,invalid.document);assert.equal(s.snapshot().revision,invalid.revision);
 assert.throws(()=>s.execute(patchCommand(invalid,'SHT-02',[{op:'set',path,value:{value:{kind:'number',value:Infinity}}}])),{code:'invalid'});
 const ordinary=patchCommand(s.snapshot(),'SHT-02',[{op:'set',path,value:{value:{kind:'string',value:'text'}}}]);s.execute(ordinary);validateDocument(s.snapshot().document);
});
test('M14 delta tracks replacement, same-count delete/add and no-op formatting changes',()=>{
 const d=fixture(),s=new DocumentSession(d),before=s.snapshot();
 assert.equal(before.document.kind,'sheets');
 const first=createCalculationUpdate(undefined,before.document,before.revision),cv=applyCalculationUpdate(undefined,first);
 const calculator=new WorkbookCalculator();calculator.calculate(cv.document);
 s.execute(setCells(s.snapshot(),d.sheets[0]!.id,[{row:1,column:1,cell:numeric(15)},{row:2,column:1,cell:null},{row:2001,column:1,cell:numeric(16)}]));
 const after=s.snapshot();assert.equal(after.document.kind,'sheets');
 const delta=createCalculationUpdate({document:before.document,revision:before.revision},after.document,after.revision);
 assert.equal(delta.kind,'delta');assert.equal(delta.sheets[0]!.changes.length,3);
 const updated=applyCalculationUpdate(cv,delta),calculated=calculator.calculate(updated.document);
 assert.deepEqual(calculated.get(d.sheets[0]!.id,1,2).value,{kind:'number',value:16});
 assert.equal(updated.document.sheets[0]!.cells['2:1'],undefined);
 assert.deepEqual(updated.document.sheets[0]!.cells['2001:1'],numeric(16));
});
