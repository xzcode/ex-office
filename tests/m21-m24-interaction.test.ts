// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetsDocument,type SlidesDocument} from '@office-ex/core';
import {extendCellFill,WorkbookCalculator,parseFormula} from '@office-ex/sheets';
import {assertSlideSessionLocks,slideSelectionLocked,snapSlideMove,setShapeGeometry,reorderShapes,removeShapes,groupShapes,locateShape} from '@office-ex/slides';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
const r=(row:number,column:number,rowCount:number,columnCount:number)=>({row,column,rowCount,columnCount});
function workbook(){
 const d=createDocument('sheets','m22-fill');d.sheets[0]!.cells={
  '1:1':{value:{kind:'number',value:2},style:{bold:true}},
  '2:1':{value:{kind:'number',value:5}},
  '1:2':{value:{kind:'formula',source:'=A1+$D$1'},numberFormat:'0.00'},
  '1:4':{value:{kind:'number',value:10}},
 };return d;
}
test('M22 drag fill extends arithmetic seeds, shifts mixed references, and supports native roundtrip/undo',()=>{
 const s=new DocumentSession(workbook(),{saved:true}),before=s.snapshot();
 s.execute(extendCellFill(before,'sheet-1',r(1,1,2,1),r(1,1,5,1)));
 let d=s.snapshot().document as SheetsDocument;assert.deepEqual([1,2,3,4,5].map(i=>d.sheets[0]!.cells[i+':1']!.value),[2,5,8,11,14].map(value=>({kind:'number',value})));
 assert.equal(d.sheets[0]!.cells['3:1']!.style?.bold,true);
 s.execute(extendCellFill(s.snapshot(),'sheet-1',r(1,2,1,1),r(1,2,5,1)));
 d=s.snapshot().document as SheetsDocument;
 const v=d.sheets[0]!.cells['5:2']!.value;assert.equal(v.kind,'formula');assert.deepEqual(parseFormula(v.source),parseFormula('=A5+$D$1'));
 const opened=openSheetsXlsx(writeSheetsXlsx(d),d.documentId,d.title).document;assert.deepEqual(new WorkbookCalculator().calculate(opened).get(opened.sheets[0]!.id,5,2).value,{kind:'number',value:24});
 s.undo();s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M22 horizontal repeat and overwrite, hidden, merged and invalid expansion guards',()=>{
 const s=new DocumentSession(workbook()),before=s.snapshot();
 assert.throws(()=>extendCellFill(before,'sheet-1',r(1,1,1,1),r(1,1,1,4)));
 assert.throws(()=>extendCellFill(before,'sheet-1',r(1,1,1,1),r(1,1,2,2)));
 const hidden=workbook();hidden.sheets[0]!.rows['3']={hidden:true};assert.throws(()=>extendCellFill(new DocumentSession(hidden).snapshot(),'sheet-1',r(1,1,2,1),r(1,1,4,1)));
 const merged=workbook();merged.sheets[0]!.merges=[r(3,1,1,2)];assert.throws(()=>extendCellFill(new DocumentSession(merged).snapshot(),'sheet-1',r(1,1,2,1),r(1,1,4,1)));
 const clean=workbook();delete clean.sheets[0]!.cells['1:2'];const h=new DocumentSession(clean);h.execute(extendCellFill(h.snapshot(),'sheet-1',r(1,1,2,1),r(1,1,2,3)));
 const filled=h.snapshot().document as SheetsDocument;assert.deepEqual(filled.sheets[0]!.cells['2:3']!.value,{kind:'number',value:5});assert.equal(filled.sheets[0]!.cells['1:3']!.style?.bold,true);
});
function deck(){
 const d=createDocument('slides','m23-lock'),geometry={x:100000,y:100000,width:200000,height:200000,rotation:0};
 d.slides[0]!.shapes=[{id:'a',type:'rect',geometry},{id:'b',type:'rect',geometry:{...geometry,x:500000}},{id:'c',type:'ellipse',geometry:{...geometry,x:900000}}];
 return new DocumentSession(d,{saved:true});
}
test('M23 session lock blocks mutation, deletion and layer crossing but permits unrelated changes',()=>{
 const s=deck(),before=s.snapshot(),locks=new Set(['b']),b=locateShape(before,'slide-1','b').shape;
 assert.equal(slideSelectionLocked(before,['b'],locks),true);assert.equal(slideSelectionLocked(before,['a'],locks),false);
 for(const cmd of [setShapeGeometry(before,'slide-1','b',{...b.geometry,x:0}),removeShapes(before,'slide-1',['b']),reorderShapes(before,'slide-1',['a'],'front')])assert.throws(()=>assertSlideSessionLocks(before,cmd,locks));
 const allowed=setShapeGeometry(before,'slide-1','a',{...b.geometry,x:50});assert.doesNotThrow(()=>assertSlideSessionLocks(before,allowed,locks));
 s.execute(allowed);s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M23 locked child prevents group transform and locked group protects children',()=>{
 const s=deck();let n=0;s.execute(groupShapes(s.snapshot(),'slide-1',['a','b'],()=> 'group-'+(++n)));
 const g=(s.snapshot().document as SlidesDocument).slides[0]!.shapes.find(s=>s.type==='group')!;
 assert.equal(g.type,'group');
 const childLocks=new Set(['a']);assert.equal(slideSelectionLocked(s.snapshot(),[g.id],childLocks),true);
 assert.throws(()=>assertSlideSessionLocks(s.snapshot(),setShapeGeometry(s.snapshot(),'slide-1',g.id,{...g.geometry,x:g.geometry.x+100}),childLocks));
 assert.equal(slideSelectionLocked(s.snapshot(),['b'],new Set([g.id])),true);
});
test('M23 guides align nearest edges, grid applies without guide, rotation bypasses snapping',()=>{
 const a={x:100,y:100,width:40,height:40,rotation:0},b={...a,x:200,y:250};
 const opt={guides:true,grid:true,gridStep:10,tolerance:5,size:{width:1000,height:1000},others:[b]};
 const out=snapSlideMove({a},{x:97,y:17},opt);assert.equal(out.geometries.a!.x,200);assert.equal(out.geometries.a!.y,120);assert.deepEqual(out.guides,[{axis:'x',value:200}]);
 const rotated=snapSlideMove({a:{...a,rotation:100}},{x:97,y:17},opt);assert.equal(rotated.geometries.a!.x,197);assert.deepEqual(rotated.guides,[]);
});
