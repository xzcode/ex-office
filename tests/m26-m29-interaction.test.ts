// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SlidesDocument,type SheetsDocument,type WriterDocument,type Table} from '@office-ex/core';
import {insertTableAfter,resizeTableColumn} from '@office-ex/writer';
import {setSheetDimensionsHidden} from '@office-ex/sheets';
import {renameSlideObject,moveSlideObjectLayer,groupShapes,assertSlideSessionLocks} from '@office-ex/slides';
import {writeWriterDocx,openWriterDocx,writeSheetsXlsx,openSheetsXlsx,writeSlidesPptx,openSlidesPptx,saveSlidesPptx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls,writeLegacyPpt,openLegacyPpt} from '@office-ex/format-service';
test('M26 resize a table boundary changes only adjacent column widths and is atomic',()=>{
 const d=createDocument('writer','m26-table'),s=new DocumentSession(d,{saved:true}),p=d.sections[0]!.blocks[0]!;
 s.execute(insertTableAfter(s.snapshot(),p.id,2,3,'table'));
 const before=s.snapshot(),table=(before.document as WriterDocument).sections[0]!.blocks[1] as Table,original=[...table.columnWidths],delta=12700*10;
 s.execute(resizeTableColumn(before,table.id,0,original[0]!+delta));
 const result=(s.snapshot().document as WriterDocument).sections[0]!.blocks[1] as Table;
 assert.deepEqual(result.columnWidths,[original[0]!+delta,original[1]!-delta,original[2]!]);assert.deepEqual(result.rows,table.rows);
 assert.throws(()=>resizeTableColumn(s.snapshot(),table.id,0,1));assert.deepEqual((openWriterDocx(writeWriterDocx(s.snapshot().document as WriterDocument),'m26-table','Table').document.sections[0]!.blocks[1] as Table).columnWidths,result.columnWidths);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M27 native hide/unhide preserves dimensions and cell values, supports sparse recovery and exact undo',()=>{
 const d=createDocument('sheets','m27-hide');d.sheets[0]!.rows['2']={height:24*9525};d.sheets[0]!.columns['3']={width:120*9525};d.sheets[0]!.cells['2:3']={value:{kind:'number',value:42}};
 const s=new DocumentSession(d,{saved:true}),before=s.snapshot(),id=d.sheets[0]!.id;
 s.execute(setSheetDimensionsHidden(before,id,'rows',2,2,true,65536));
 s.execute(setSheetDimensionsHidden(s.snapshot(),id,'columns',3,1,true,256));
 const hidden=s.snapshot().document as SheetsDocument;
 assert.equal(hidden.sheets[0]!.rows['2']!.height,24*9525);assert.equal(hidden.sheets[0]!.columns['3']!.width,120*9525);
 for(const reopened of [openSheetsXlsx(writeSheetsXlsx(hidden),'m27-hide').document,openLegacyXls(writeLegacyXls(hidden),'m27-hide').document]){
  const sheet=reopened.sheets[0]!;assert.equal(sheet.rows['2']!.hidden,true);assert.equal(sheet.rows['3']!.hidden,true);assert.equal(sheet.columns['3']!.hidden,true);assert.deepEqual(sheet.cells['2:3']!.value,{kind:'number',value:42});
 }
 s.execute(setSheetDimensionsHidden(s.snapshot(),id,'rows',1,65536,false,65536));
 s.execute(setSheetDimensionsHidden(s.snapshot(),id,'columns',1,256,false,256));
 assert.deepEqual(s.snapshot().document,before.document);
 assert.throws(()=>setSheetDimensionsHidden(s.snapshot(),id,'columns',1,256,true,256));
 for(let i=0;i<4;i++)s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
function deck(){const d=createDocument('slides','m28-name'),geometry={x:158750,y:158750,width:1587500,height:793750,rotation:0};d.slides[0]!.shapes=[
 {id:'a',type:'rect',geometry},{id:'b',type:'ellipse',geometry:{...geometry,x:3175000}},{id:'c',type:'rect',geometry:{...geometry,x:6350000}}];return new DocumentSession(d,{saved:true});}
test('M28 native object names roundtrip Unicode in PPTX and PPT independently of model ID',()=>{
 const s=deck(),before=s.snapshot();s.execute(renameSlideObject(before,'slide-1','b','标题 & 景観'));
 const d=s.snapshot().document as SlidesDocument;
 for(const opened of [openSlidesPptx(writeSlidesPptx(d),'m28-name').document,openLegacyPpt(writeLegacyPpt(d),'m28-name').document])assert.equal(opened.slides[0]!.shapes[1]!.name,'标题 & 景観');
 assert.equal(d.slides[0]!.shapes[1]!.id,'b');assert.throws(()=>renameSlideObject(s.snapshot(),'slide-1','b',' '));assert.throws(()=>renameSlideObject(s.snapshot(),'slide-1','b','bad\nname'));s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M28 rename-only source save preserves all unrelated PPTX package members and native XML payload',()=>{
 const s=deck(),bytes=writeSlidesPptx(s.snapshot().document as SlidesDocument),source=openSlidesPptx(bytes,'m28-name'),q=new DocumentSession(source.document,{saved:true}),slide=source.document.slides[0]!,shape=slide.shapes[0]!;
 q.execute(renameSlideObject(q.snapshot(),slide.id,shape.id,'Review label'));
 const output=saveSlidesPptx(bytes,q.snapshot().document as SlidesDocument),a=openOpc(bytes),b=openOpc(output);
 for(const [path,data]of a.parts)if(path!=='ppt/slides/slide1.xml')assert.deepEqual(b.parts.get(path),data,path);
 assert.equal(openSlidesPptx(output,'m28-name').document.slides[0]!.shapes[0]!.name,'Review label');
});
test('M28 direct layer drop changes actual z-order in one edit and protects locked or cross-group moves',()=>{
 const s=deck(),before=s.snapshot(),cmd=moveSlideObjectLayer(before,'slide-1','a','c',true);
 assert.throws(()=>assertSlideSessionLocks(before,cmd,new Set(['b'])));
 s.execute(cmd);assert.deepEqual((s.snapshot().document as SlidesDocument).slides[0]!.shapes.map(s=>s.id),['b','c','a']);s.undo();
 assert.deepEqual(s.snapshot().document,before.document);
 let n=0;s.execute(groupShapes(s.snapshot(),'slide-1',['a','b'],()=> 'group-'+(++n)));
 assert.throws(()=>moveSlideObjectLayer(s.snapshot(),'slide-1','a','c',true));
});
