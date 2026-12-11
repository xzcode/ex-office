// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,committedPathsBetween,patchCommand,previewModelPatch,cloneData,type CellValue} from '@office-ex/core';
import {createCalculationUpdate,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate,WorkbookCalculator,setCells,formatCells,type WorkbookSnapshot,type WorkerCalculationUpdate} from '@office-ex/sheets';
const num=(value:number)=>({value:{kind:'number' as const,value}});
function book(s:DocumentSession){const d=s.snapshot().document;assert.equal(d.kind,'sheets');return d;}
function fixture(){
 const d=createDocument('sheets','packed-calc'),sheet=d.sheets[0]!;
 for(let row=1;row<=1000;row++)for(let col=1;col<=10;col++)sheet.cells[row+':'+col]=num(row*10+col);
 sheet.cells['1:2']={value:{kind:'formula',source:'=A1+1'}};
 sheet.cells['1:3']={value:{kind:'string',value:'Unicode 中文😀'},style:{bold:true}};
 sheet.cells['1:4']={value:{kind:'boolean',value:true}};
 sheet.cells['1:5']={value:{kind:'blank'},numberFormat:'0.00'};
 sheet.cells['1:6']={value:{kind:'error',value:'#N/A'}};
 sheet.cells['1048576:16384']=num(-0);
 d.sheets.push({id:'other',name:'Other',cells:{'1:1':{value:{kind:'formula',source:'=Sheet1!B1*2'}}},rows:{},columns:{},merges:[]});
 return new DocumentSession(d);
}
test('M14 packed worker transport preserves scalar types, max coordinates and transfers only fresh buffers',()=>{
 const session=fixture(),snapshot=session.snapshot(),doc=book(session);
 const packed=createWorkerCalculationUpdate(undefined,doc,snapshot.revision);
 assert.equal(packed.kind,'packed-full');
 const originalLengths=packed.sheets.map(s=>s.numbers.length);
 const wire=structuredClone(packed,{transfer:packed.sheets.map(s=>s.numbers.buffer)});
 assert.ok(packed.sheets.every(s=>s.numbers.length===0));
 assert.deepEqual(wire.sheets.map(s=>s.numbers.length),originalLengths);
 assert.doesNotMatch(JSON.stringify(wire.sheets[0]!.other),/style|numberFormat|bold/);
 const unpacked=unpackWorkerCalculationUpdate(wire),ordinary=createCalculationUpdate(undefined,doc,snapshot.revision);
 assert.deepEqual(unpacked,ordinary);
 const calc=new WorkbookCalculator(),state=applyCalculationUpdate(undefined,unpacked);
 assert.deepEqual(calc.calculate(state.document).get('other',1,1).value,{kind:'number',value:24});
 assert.deepEqual(book(session).sheets[0]!.cells['1048576:16384'],num(-0));
});
test('M14 packed worker decoder rejects malformed coordinates, numbers, duplicate and invalid scalar payloads',()=>{
 const full=()=>({kind:'packed-full' as const,documentId:'packed-test',revision:0,sheets:[{id:'s',name:'Sheet',numbers:new Float64Array([0,1]),other:[] as [string,Exclude<CellValue,{kind:'number'}>][]}]});
 for(const numbers of [[0,Infinity],[0,NaN],[-1,2],[16384*1048576,2],[.5,1],[0,1,0,2],[0]]){
  const u=full();u.sheets[0]!.numbers=new Float64Array(numbers);assert.throws(()=>unpackWorkerCalculationUpdate(u),{code:'invalid'});
 }
 for(const other of [[['1:1',{kind:'string',value:'duplicate'}]],[['0:1',{kind:'boolean',value:true}]],[['2:1',{kind:'formula',source:'invalid'}]],[['2:1',{kind:'boolean',value:1}]]] as unknown[][]){
  const u=full();u.sheets[0]!.other=other as never;assert.throws(()=>unpackWorkerCalculationUpdate(u),{code:'invalid'});
 }
});
test('M14 committed paths are root-bound, immutable, adjacent and preserve undo/redo and fallback semantics',()=>{
 const session=fixture(),initial=session.snapshot(),doc=book(session),id=doc.sheets[0]!.id;
 const command=setCells(initial,id,[{row:1,column:1,cell:num(90)}]);
 const preview=previewModelPatch(initial,command);assert.equal(committedPathsBetween(doc,preview.document),undefined);
 session.execute(command);
 let next=session.snapshot(),after=book(session);
 const paths=committedPathsBetween(doc,after);assert.deepEqual(paths,[['sheets',0,'cells','1:1']]);assert.ok(Object.isFrozen(paths)&&Object.isFrozen(paths![0]));
 assert.equal(committedPathsBetween(cloneData(doc),after),undefined);
 const fallback=(before:WorkbookSnapshot,rev:number,after:WorkbookSnapshot,next:number)=>createCalculationUpdate({document:cloneData(before),revision:rev},cloneData(after),next);
 assert.deepEqual(createCalculationUpdate({document:doc,revision:initial.revision},after,next.revision),fallback(doc,initial.revision,after,next.revision));
 const beforeUndo=after,rev=next.revision;
 session.undo();next=session.snapshot();after=book(session);
 assert.ok(committedPathsBetween(beforeUndo,after));assert.deepEqual(createCalculationUpdate({document:beforeUndo,revision:rev},after,next.revision),fallback(beforeUndo,rev,after,next.revision));
 const beforeRedo=after,redoRev=next.revision;session.redo();next=session.snapshot();after=book(session);
 assert.ok(committedPathsBetween(beforeRedo,after));assert.deepEqual(createCalculationUpdate({document:beforeRedo,revision:redoRev},after,next.revision),fallback(beforeRedo,redoRev,after,next.revision));
 assert.equal(committedPathsBetween(doc,after),undefined);
 assert.deepEqual(createCalculationUpdate({document:doc,revision:initial.revision},after,next.revision),fallback(doc,initial.revision,after,next.revision));
 const beforeFormat=after,formatRev=next.revision;session.execute(formatCells(next,id,{row:1,column:1,rowCount:1,columnCount:1},{style:{bold:true}}));
 assert.deepEqual(createCalculationUpdate({document:beforeFormat,revision:formatRev},book(session),session.revision),{kind:'delta',baseRevision:formatRev,revision:session.revision,documentId:doc.documentId,sheets:[]});
 const beforeStructural=book(session),structuralRev=session.revision;
 session.execute(patchCommand(session.snapshot(),'SHT-02',[{op:'set',path:['sheets',0,'cells','1:1','value'],value:{kind:'number',value:91}}]));
 assert.deepEqual(createCalculationUpdate({document:beforeStructural,revision:structuralRev},book(session),session.revision),fallback(beforeStructural,structuralRev,book(session),session.revision));
});
