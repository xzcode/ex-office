// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetsDocument,type SlidesDocument,type Shape} from '@office-ex/core';
import {extendCellFill,WorkbookCalculator,parseFormula} from '@office-ex/sheets';
import {setSlideObjectHidden,groupShapes,locateShape,setShapeGeometry,assertSlideSessionLocks} from '@office-ex/slides';
import {writeSlidesPptx,openSlidesPptx,saveSlidesPptx,openOpc,writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
import {buildSlideScene,hitTest,walkSlideScene} from '@office-ex/render';
import {writeLegacyPpt,writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
const r=(row:number,column:number,rowCount:number,columnCount:number)=>({row,column,rowCount,columnCount});
const sheets=(s:DocumentSession)=>s.snapshot().document as SheetsDocument;
test('M25 extend arithmetic series upward and leftward with signed offsets and stable undo',()=>{
 const d=createDocument('sheets','reverse-fill');d.sheets[0]!.cells={
  '4:1':{value:{kind:'number',value:10},style:{bold:true}},'5:1':{value:{kind:'number',value:13}},
  '8:4':{value:{kind:'number',value:20}},'8:5':{value:{kind:'number',value:25}},
 };
 const s=new DocumentSession(d,{saved:true}),before=s.snapshot();
 s.execute(extendCellFill(before,'sheet-1',r(4,1,2,1),r(1,1,5,1)));
 assert.deepEqual([1,2,3,4,5].map(i=>sheets(s).sheets[0]!.cells[i+':1']!.value),[1,4,7,10,13].map(value=>({kind:'number',value})));
 assert.equal(sheets(s).sheets[0]!.cells['2:1']!.style?.bold,true);
 s.execute(extendCellFill(s.snapshot(),'sheet-1',r(8,4,1,2),r(8,1,1,5)));
 assert.deepEqual([1,2,3,4,5].map(i=>sheets(s).sheets[0]!.cells['8:'+i]!.value),[5,10,15,20,25].map(value=>({kind:'number',value})));
 for(const reopened of [openSheetsXlsx(writeSheetsXlsx(sheets(s)),d.documentId,d.title).document,openLegacyXls(writeLegacyXls(sheets(s)),d.documentId,d.title).document])assert.deepEqual(reopened.sheets[0]!.cells['8:1']!.value,{kind:'number',value:5});
 s.undo();s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M25 reverse repeated seed shifts relative formulas and preserves absolute references; overwrite requires explicit consent',()=>{
 const d=createDocument('sheets','reverse-formula');d.sheets[0]!.cells={
 '1:1':{value:{kind:'number',value:100}},'4:4':{value:{kind:'formula',source:'=D3+$A$1'}},'5:4':{value:{kind:'formula',source:'=D3+$A$1'}},
 '2:4':{value:{kind:'string',value:'Existing'}},'8:3':{value:{kind:'string',value:'Alpha'}},'8:4':{value:{kind:'string',value:'Beta'}}
 };
 const s=new DocumentSession(d,{saved:true}),before=s.snapshot();
 assert.throws(()=>extendCellFill(before,'sheet-1',r(4,4,2,1),r(2,4,4,1)));
 assert.deepEqual(s.snapshot(),before);
 s.execute(extendCellFill(before,'sheet-1',r(4,4,2,1),r(2,4,4,1),true));
 for(const [key,formula] of [['2:4','=D1+$A$1'],['3:4','=D1+$A$1']]){
  const v=sheets(s).sheets[0]!.cells[key!]!.value;assert.equal(v.kind,'formula');assert.deepEqual(parseFormula(v.source),parseFormula(formula!));
 }
 s.execute(extendCellFill(s.snapshot(),'sheet-1',r(8,3,1,2),r(8,1,1,4)));
 assert.deepEqual([1,2,3,4].map(i=>sheets(s).sheets[0]!.cells['8:'+i]!.value),['Alpha','Beta','Alpha','Beta'].map(value=>({kind:'string',value})));
 s.undo();s.undo();assert.deepEqual(s.snapshot().document,before.document);
 // An overwrite grant must not waive merge, table, hidden or range checks.
 const hidden=createDocument('sheets','hidden-fill');hidden.sheets[0]!.rows['2']={hidden:true};hidden.sheets[0]!.cells['3:1']={value:{kind:'number',value:8}};
 assert.throws(()=>extendCellFill(new DocumentSession(hidden).snapshot(),'sheet-1',r(3,1,1,1),r(1,1,3,1),true));
});
function presentation(){
 const d=createDocument('slides','visibility');const g={x:100000,y:100000,width:900000,height:600000,rotation:0};
 d.slides[0]!.shapes=[{id:'back',type:'rect',geometry:g,fill:{kind:'rgba',red:200,green:0,blue:0,alpha:255}},{id:'front',type:'text',geometry:g,runs:[{id:'r1',type:'text',text:'Hidden object stays in the file'}]}];
 return new DocumentSession(d,{saved:true});
}
test('M25 native PPTX object hide/show: skip hit tests and visible projection, preserve text and source parts, undo',()=>{
 const s=presentation(),before=s.snapshot(),base=writeSlidesPptx(before.document as SlidesDocument),old=openSlidesPptx(base,'visibility','Visibility'),q=new DocumentSession(old.document,{saved:true});
 const slide=old.document.slides[0]!,front=slide.shapes[1]!,p={x:120000,y:120000};
 assert.equal(hitTest(slide.shapes,p),front.id);
 q.execute(setSlideObjectHidden(q.snapshot(),slide.id,[front.id],true));
 const model=q.snapshot().document as SlidesDocument;
 assert.equal(model.slides[0]!.shapes[1]!.hidden,true);
 assert.equal(hitTest(model.slides[0]!.shapes,p),model.slides[0]!.shapes[0]!.id);
 const scene=buildSlideScene(q.snapshot(),slide.id);
 assert.equal([...walkSlideScene(scene.shapes)].length,2);assert.equal([...walkSlideScene(scene.shapes,true)].length,1);
 const saved=saveSlidesPptx(base,model),pkg=openOpc(saved),original=openOpc(base);
 assert.match(new TextDecoder().decode(pkg.parts.get('ppt/slides/slide1.xml')!),/hidden="1"/);
 for(const [path,bytes]of original.parts)if(path!=='ppt/slides/slide1.xml')assert.deepEqual(pkg.parts.get(path),bytes,path);
 const reopened=openSlidesPptx(saved,'visibility','Visibility');
 assert.equal(reopened.document.slides[0]!.shapes[1]!.hidden,true);
 const content=reopened.document.slides[0]!.shapes[1]!;assert.equal(content.type,'text');assert.equal(content.runs[0]!.text,'Hidden object stays in the file');
 assert.throws(()=>writeLegacyPpt(model));
 const next=new DocumentSession(reopened.document);next.execute(setSlideObjectHidden(next.snapshot(),slide.id,[content.id],false));
 assert.equal(openSlidesPptx(saveSlidesPptx(saved,next.snapshot().document as SlidesDocument),'visibility','Visibility').document.slides[0]!.shapes[1]!.hidden,undefined);
 q.undo();assert.deepEqual(q.snapshot().document,old.document);
});
test('M25 nested group hide preserves child flags and protected locks; hidden group removes descendants from visible scene',()=>{
 const s=presentation();let n=0;s.execute(groupShapes(s.snapshot(),'slide-1',['back','front'],()=> 'group-'+(++n)));
 const group=(s.snapshot().document as SlidesDocument).slides[0]!.shapes[0]!;assert.equal(group.type,'group');
 s.execute(setSlideObjectHidden(s.snapshot(),'slide-1',['front'],true));
 const visible=buildSlideScene(s.snapshot(),'slide-1');assert.equal([...walkSlideScene(visible.shapes,true)].length,2);
 const hideGroup=setSlideObjectHidden(s.snapshot(),'slide-1',[group.id],true);
 assert.throws(()=>assertSlideSessionLocks(s.snapshot(),hideGroup,new Set(['front'])));
 s.execute(hideGroup);assert.equal([...walkSlideScene(buildSlideScene(s.snapshot(),'slide-1').shapes,true)].length,0);
 const bytes=writeSlidesPptx(s.snapshot().document as SlidesDocument),q=new DocumentSession(openSlidesPptx(bytes,'visibility','Visibility').document);
 const native=(q.snapshot().document as SlidesDocument).slides[0]!.shapes[0]!;assert.equal(native.type,'group');assert.equal(native.hidden,true);assert.equal(native.children[1]!.hidden,true);
 q.execute(setSlideObjectHidden(q.snapshot(),'slide-1',[native.id],false));
 assert.equal([...walkSlideScene(buildSlideScene(q.snapshot(),'slide-1').shapes,true)].length,2);
});
