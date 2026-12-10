// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,validateDocument} from '@office-ex/core';
import {insertLayoutSlide,setSlideTransition,duplicateSlide} from '@office-ex/slides';
import {writeSlidesPptx,openSlidesPptx,saveSlidesPptx,openOpc,writeZip} from '@office-ex/ooxml';
import {writeLegacyPpt} from '@office-ex/format-service';
const labels={title:'Title',subtitle:'Subtitle',body:'Content',second:'Column two'};
const deck=(s:DocumentSession)=>{const d=s.snapshot().document;assert.equal(d.kind,'slides');return d;};
test('M12 layout templates generate native editable objects and retain undo/redo',()=>{
 const s=new DocumentSession(createDocument('slides','m12-template'));let n=0;const id=()=> 'node-'+(++n);
 for(const [i,preset]of ['title','content','two-column'].entries()){
  s.execute(insertLayoutSlide(s.snapshot(),i+1,preset as 'title'|'content'|'two-column',labels,id));
 }
 const d=deck(s);assert.equal(d.slides.length,4);
 assert.deepEqual(d.slides.slice(1).map(s=>s.shapes.filter(x=>x.type==='text').length),[2,2,3]);
 for(const slide of d.slides)for(const shape of slide.shapes){assert.ok(shape.geometry.x>=0&&shape.geometry.y>=0&&shape.geometry.x+shape.geometry.width<=d.size.width&&shape.geometry.y+shape.geometry.height<=d.size.height);}
 s.undo();assert.equal(deck(s).slides.length,3);s.redo();assert.deepEqual(deck(s),d);
 const read=openSlidesPptx(writeSlidesPptx(d),d.documentId,d.title).document;
 assert.deepEqual(read.slides.slice(1).map(s=>s.shapes.filter(x=>x.type==='text').length),[2,2,3]);
});
test('M12 transitions are native PPTX data, bulk-undoable and source-preserving',()=>{
 const s=new DocumentSession(createDocument('slides','m12-transition'));let n=0;const id=()=> 'node-'+(++n);
 s.execute(insertLayoutSlide(s.snapshot(),1,'content',labels,id));
 const d=deck(s),bytes=writeSlidesPptx(d),source=openSlidesPptx(bytes,d.documentId,d.title),edit=new DocumentSession(source.document);
 const ids=deck(edit).slides.map(s=>s.id),before=edit.snapshot();
 edit.execute(setSlideTransition(before,ids,{kind:'wipe',speed:'slow',direction:'r'}));
 assert.equal(edit.historyUsage.items,1);edit.undo();assert.deepEqual(edit.snapshot().document,before.document);edit.redo();
 const changed=saveSlidesPptx(bytes,deck(edit)),read=openSlidesPptx(changed,d.documentId,d.title).document;
 assert.deepEqual(read.slides.map(s=>s.transition),ids.map(()=>({kind:'wipe',speed:'slow',direction:'r'})));
 const a=openOpc(bytes),b=openOpc(changed);
 for(const [path,data]of a.parts)if(!/^ppt\/slides\/slide\d+\.xml$/.test(path))assert.deepEqual(b.parts.get(path),data,path);
 const next=new DocumentSession(read);
 next.execute(setSlideTransition(next.snapshot(),[read.slides[0]!.id],{kind:'fade',speed:'med'}));
 next.execute(setSlideTransition(next.snapshot(),[read.slides[1]!.id],null));
 const reopened=openSlidesPptx(saveSlidesPptx(changed,deck(next)),d.documentId,d.title).document;
 assert.deepEqual(reopened.slides.map(s=>s.transition),[{kind:'fade',speed:'med'},undefined]);
 assert.throws(()=>writeLegacyPpt(deck(next)));
 assert.throws(()=>setSlideTransition(next.snapshot(),[ids[0]!],{kind:'wipe',speed:'slow',direction:'x'} as never));
 const p=openOpc(changed),parts=new Map(p.parts),path='ppt/slides/slide1.xml';
 parts.set(path,new TextEncoder().encode(new TextDecoder().decode(parts.get(path)!).replace('spd="slow"','spd="slow" advTm="3000"')));
 assert.throws(()=>openSlidesPptx(writeZip(parts),d.documentId,d.title));
});
