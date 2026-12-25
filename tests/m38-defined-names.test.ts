// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,validateDocument,type SheetsDocument,type DocumentSnapshot} from '@office-ex/core';
import {WorkbookCalculator,changeDefinedName,definedNameUsage,validateDefinedNameProfile,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate,renameSheet,insertRows,formulaIsSupported,parseFormula} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';

const n=(value:number)=>({value:{kind:'number' as const,value}});
const f=(source:string)=>({value:{kind:'formula' as const,source}});
function fixture():SheetsDocument{
 const d=createDocument('sheets','m38-names');
 d.sheets[0]!.name='Data';
 d.sheets[1]={id:'sheet-2',name:'Other',cells:{},rows:{},columns:{},merges:[]};
 Object.assign(d.sheets[0]!.cells,{'1:1':n(10),'2:1':n(20),'3:1':n(30)});
 d.definedNames=[
  {name:'Values',source:'=Data!$A$1:$A$3',comment:'Source values'},
  {name:'Tax',source:'=0.1'},
  {name:'Tax',sheetId:'sheet-2',source:'=0.2'},
  {name:'Subtotal',source:'=SUM(Values)'},
  {name:'DoubleIt',source:'=LAMBDA(x,x*2)'},
  {name:'WithTax',source:'=LAMBDA(x,x*(1+Tax))'},
  {name:'TripleIt',sheetId:'sheet-2',source:'=LAMBDA(x,x*3)'},
 ];
 return d;
}
function snap(d:SheetsDocument):DocumentSnapshot{return {document:d,revision:0,contentId:'m38'} as DocumentSnapshot;}
function val(c:WorkbookCalculator,d:SheetsDocument,sheet:string,row:number,col:number){return c.calculate(d).get(sheet,row,col).value;}
test('M38 workbook/sheet scope, case-insensitive names, named ranges and lexical shadowing',()=>{
 const d=fixture(),s=d.sheets[0]!,o=d.sheets[1]!;
 Object.assign(s.cells,{'1:2':f('=SUM(VALUES)'),'2:2':f('=Subtotal'),'3:2':f('=Tax'),'4:2':f('=LET(Tax,5,Tax+1)'),'5:2':f('=DoubleIt(4)')});
 Object.assign(o.cells,{'1:2':f('=tax'),'2:2':f('=WithTax(100)'),'3:2':f('=TripleIt(4)'),'4:2':f('=DoubleIt(5)')});
 const c=new WorkbookCalculator(),r=c.calculate(d);
 for(const [sheet,row,wanted]of [['sheet-1',1,60],['sheet-1',2,60],['sheet-1',3,0.1],['sheet-1',4,6],['sheet-1',5,8],['sheet-2',1,0.2],['sheet-2',2,110],['sheet-2',3,12],['sheet-2',4,10]] as const){
  const v=r.get(sheet,row,2).value;assert.equal(v?.kind,'number');assert.ok(Math.abs((v as {value:number}).value-wanted)<1e-10);
 }
 assert.equal(formulaIsSupported(parseFormula('=DoubleIt(2)')),false);
 assert.equal(formulaIsSupported(parseFormula('=DoubleIt(2)'),new Set(['DOUBLEIT'])),true);
});
test('M38 named dependencies recalculate after input changes and after definition changes',()=>{
 const d=fixture();d.sheets[1]!.cells['1:1']=f('=Subtotal');d.sheets[0]!.cells['4:1']=f('=DoubleIt(Subtotal)');
 const c=new WorkbookCalculator();assert.deepEqual(val(c,d,'sheet-1',4,1),n(120).value);
 const next=structuredClone(d);next.sheets[0]!.cells['1:1']=n(40);
 const r=c.calculate(next);assert.deepEqual(r.get('sheet-1',4,1).value,n(180).value);assert.deepEqual(r.get('sheet-2',1,1).value,n(90).value);
 const changed=structuredClone(next);changed.definedNames!.find(x=>x.name==='DoubleIt')!.source='=LAMBDA(x,x*3)';
 assert.deepEqual(val(c,changed,'sheet-1',4,1),n(270).value);
});
test('M38 scoped lambda recursion and cyclic name definitions are bounded',()=>{
 const d=fixture();d.definedNames!.push({name:'FactorialIt',source:'=LAMBDA(x,IF(x=0,1,x*FactorialIt(x-1)))'},{name:'LoopFirst',source:'=LoopSecond'},{name:'LoopSecond',source:'=LoopFirst'});
 d.sheets[0]!.cells['1:2']=f('=FactorialIt(5)');d.sheets[0]!.cells['2:2']=f('=LoopFirst');
 const r=new WorkbookCalculator().calculate(d);assert.deepEqual(r.get('sheet-1',1,2).value,n(120).value);assert.deepEqual(r.get('sheet-1',2,2).value,{kind:'error',value:'#REF!'});
});
test('M38 usage and atomic rename preserve lexical parameters and scope; in-use deletion is guarded',()=>{
 const d=fixture();d.sheets[0]!.cells['1:2']=f('=SUM(Values)');d.sheets[0]!.cells['2:2']=f('=LET(Values,7,Values+1)');
 d.sheets[1]!.cells['1:2']=f('=DoubleIt(2)');
 assert.deepEqual(definedNameUsage(d,{name:'Values'}),{cells:1,definitions:1});
 assert.throws(()=>changeDefinedName(snap(d),{name:'Values'},undefined),/in use/i);
 const cmd=changeDefinedName(snap(d),{name:'Values'},{name:'Amounts',source:'=Data!$A$1:$A$3',comment:'Source values'});
 assert.equal(cmd.type,'model.patch');
 const ops=cmd.payload.operations;
 assert.ok(ops.some(op=>op.path.join('/')==='sheets/0/cells/1:2/value'));
 assert.ok(!ops.some(op=>op.path.join('/')==='sheets/0/cells/2:2/value'));
 const renamed=ops.find(op=>op.path[0]==='definedNames');
 assert.equal(renamed?.op,'set');
 if(renamed?.op==='set')assert.equal((renamed.value as typeof d.definedNames)!.find(x=>x.name==='Subtotal')?.source,'=SUM(Amounts)');
 // Use actual session for transaction and undo below, preserving exact source snapshot.
 const session=new DocumentSession(d);const before=session.snapshot();
 const renamedCmd=changeDefinedName(before,{name:'DoubleIt'},{name:'TwiceIt',source:'=LAMBDA(x,x*2)'});
 assert.ok(session.execute(renamedCmd));
 assert.equal((session.snapshot().document as SheetsDocument).definedNames!.find(x=>x.name==='TwiceIt')?.source,'=LAMBDA(x,x*2)');
 assert.ok(session.undo());
 assert.deepEqual(session.snapshot().document,before.document);
});
test('M38 validates profile, refuses relative references, ambiguous callable names, new builtin names, duplicate scope and legacy conversion',()=>{
 const d=fixture();
 for(const invalid of [{name:'A1',source:'=1'},{name:'SUM',source:'=LAMBDA(x,x+1)'},{name:'Tax',source:'=1'},{name:'BadRel',source:'=Data!A1'},{name:'BadExternal',source:"='[external.xlsx]Data'!$A$1"}]){
  const next=structuredClone(d);next.definedNames!.push(invalid);assert.throws(()=>validateDefinedNameProfile(next));
 }
 // Static imported names remain readable after function expansion; new
 // colliding names and ambiguous callable definitions are still guarded.
 const session=new DocumentSession(d);
 assert.throws(()=>changeDefinedName(session.snapshot(),undefined,{name:'SUM',source:'=1'}),/conflicts with a builtin/i);
 assert.throws(()=>writeLegacyXls(d),/defined names/i);
 validateCatalogs();validateDocument(d);
});
test('M38 worker transport retains definitions and sends full update for definition changes',()=>{
 const d=fixture();const update=createWorkerCalculationUpdate(undefined,d,1);
 const prior=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(update));
 assert.deepEqual(prior.document.definedNames,d.definedNames);
 const changed=structuredClone(d);changed.definedNames![0]!.source='=Data!$A$1:$A$2';
 const diff=createWorkerCalculationUpdate(prior,changed,2);
 assert.equal(diff.kind,'full');assert.deepEqual(applyCalculationUpdate(prior,unpackWorkerCalculationUpdate(diff)).document.definedNames,changed.definedNames);
});
test('M38 native XLSX names, scope and LAMBDA survive calculation and save/reopen',()=>{
 const d=fixture();d.sheets[0]!.cells['1:2']=f('=Subtotal');d.sheets[0]!.cells['2:2']=f('=DoubleIt(3)');d.sheets[1]!.cells['1:1']=f('=Tax');
 const bytes=writeSheetsXlsx(d),opc=openOpc(bytes),workbook=new TextDecoder().decode(opc.parts.get('xl/workbook.xml')!);
 assert.match(workbook,/name="Values"/);assert.match(workbook,/name="Tax" localSheetId="1"/);assert.match(workbook,/_xlfn\.LAMBDA\(_xlpm\.x/);
 const opened=openSheetsXlsx(bytes,'m38-names');
 assert.equal(opened.document.definedNames?.length,7);
 assert.equal(opened.document.definedNames?.find(x=>x.name==='Tax'&&x.sheetId)?.sheetId,'sheet-2');
 assert.deepEqual(opened.document.definedNames?.find(x=>x.name==='DoubleIt'),{name:'DoubleIt',source:'=LAMBDA(x,x*2)'});
 assert.deepEqual(new Map(opened.cachedValues).get('sheet-1!2:2'),n(6).value);
 opened.document.sheets[0]!.cells['1:1']=n(40);
 const saved=saveSheetsXlsx(bytes,opened.document),after=openSheetsXlsx(saved,'m38-names');
 assert.deepEqual(new Map(after.cachedValues).get('sheet-1!1:2'),n(90).value);
 assert.equal(after.document.definedNames?.length,7);
});
