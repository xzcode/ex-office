// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,makeImageResource,projectParagraph,type WriterDocument} from '@office-ex/core';
import {insertWriterPageBreak,moveWriterImageToOwnParagraph,insertImageAt,insertTableAfter,tableCellLocation,locateParagraph,type WriterRange} from '@office-ex/writer';
import {writeWriterDocx,openWriterDocx,saveWriterDocx,openOpc} from '@office-ex/ooxml';
import {writeLegacyDoc,openLegacyDoc} from '@office-ex/format-service';
import {PNG} from './writer-image-fixture.js';
const r=(a:string,start:number,b=a,end=start):WriterRange=>({anchor:{paragraphId:a,offset:start},focus:{paragraphId:b,offset:end}});
function document(){const d=createDocument('writer','m163');d.sections[0]!.blocks=[
 {id:'p1',type:'paragraph',runs:[{id:'r1',type:'text',text:'Left',style:{bold:true}},{id:'r2',type:'text',text:'Right',style:{italic:true}}]},
 {id:'p2',type:'paragraph',style:{alignment:'center'},runs:[{id:'r3',type:'text',text:'Second'}]}];return d;}
const model=(s:DocumentSession)=>s.snapshot().document as WriterDocument;
const summary=(d:WriterDocument)=>d.sections[0]!.blocks.map(p=>p.type==='paragraph'?projectParagraph(p):p.type);
test('M16.3 a caret page break splits formatted runs and round-trips both DOCX and DOC atomically',()=>{
 const d=document(),s=new DocumentSession(d,{saved:true}),before=s.snapshot();
 const plan=insertWriterPageBreak(before,r('p1',4),'break');s.execute(plan.command);
 assert.deepEqual(summary(model(s)),['Left','page-break','Right','Second']);
 assert.equal(locateParagraph(s.snapshot(),plan.caret.paragraphId).text,'Right');assert.equal(plan.caret.offset,0);
 assert.equal(locateParagraph(s.snapshot(),'p1').runs[0]!.id,'r1');
 assert.equal(locateParagraph(s.snapshot(),plan.caret.paragraphId).runs[0]!.id,'r2');
 assert.equal(s.historyUsage.items,1);
 const native=model(s);
 for(const read of [openWriterDocx(writeWriterDocx(native),d.documentId,d.title),openLegacyDoc(writeLegacyDoc(native),d.documentId,d.title)]){
  assert.deepEqual(summary(read.document as WriterDocument),['Left','page-break','Right','Second']);
 }
 s.undo();assert.deepEqual(s.snapshot().document,before.document);assert.equal(s.dirty,false);
});
test('M16.3 start and end breaks preserve the next caret and avoid a redundant empty prefix',()=>{
 const s=new DocumentSession(document());
 const start=insertWriterPageBreak(s.snapshot(),r('p1',0),'start');s.execute(start.command);
 assert.deepEqual(start.caret,{paragraphId:'p1',offset:0});
 assert.deepEqual(summary(model(s)),['page-break','LeftRight','Second']);s.undo();
 const end=insertWriterPageBreak(s.snapshot(),r('p1',9),'end');s.execute(end.command);
 assert.deepEqual(summary(model(s)),['LeftRight','page-break','','Second']);
 assert.equal(locateParagraph(s.snapshot(),end.caret.paragraphId).text,'');
});
test('M16.3 reverse selected text is replaced with a page break in one transaction; original DOCX source is preserved',()=>{
 const d=document(),source=openWriterDocx(writeWriterDocx(d),d.documentId,d.title),s=new DocumentSession(source.document,{saved:true});
 const before=s.snapshot(),[a,b]=source.document.sections[0]!.blocks,plan=insertWriterPageBreak(before,r(b!.id,3,a!.id,4),'range');s.execute(plan.command);
 assert.deepEqual(summary(model(s)),['Left','page-break','ond']);
 assert.equal(locateParagraph(s.snapshot(),plan.caret.paragraphId).paragraph.style?.alignment,'center');
 const output=saveWriterDocx(source,model(s));
 assert.deepEqual(summary(openWriterDocx(output,d.documentId,d.title).document as WriterDocument),['Left','page-break','ond']);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M16.3 structural guards keep table cell and bookmarked paragraphs intact',()=>{
 const s=new DocumentSession(document());
 s.execute(insertTableAfter(s.snapshot(),'p1',1,1,'table'));const block=model(s).sections[0]!.blocks[1]!;assert.equal(block.type,'table');
 const cell=block.rows[0]!.cells[0]!.blocks[0]!;
 assert.ok(tableCellLocation(s.snapshot(),cell.id));assert.throws(()=>insertWriterPageBreak(s.snapshot(),r(cell.id,0),'cell-break'));
 const d=document(),p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');
 p.nativeBookmarks=[{kind:'start',edge:'start',id:1,name:'Bookmark1'},{kind:'end',edge:'end',id:1}];
 const bookmarked=new DocumentSession(d);assert.throws(()=>insertWriterPageBreak(bookmarked.snapshot(),r('p1',3),'bookmark'));
});
test('M16.3 page break before an ordinary inline image preserves exact resource bytes and run identity',()=>{
 const s=new DocumentSession(document());s.execute(insertImageAt(s.snapshot(),'p1',4,4,makeImageResource(PNG),'picture'));
 const before=model(s),p=locateParagraph(s.snapshot(),'p1').paragraph,original=p.runs.find(run=>run.type==='image');assert.ok(original);
 const plan=insertWriterPageBreak(s.snapshot(),r('p1',4),'image-break');s.execute(plan.command);
 assert.deepEqual(locateParagraph(s.snapshot(),plan.caret.paragraphId).runs.find(run=>run.type==='image'),original);
 assert.deepEqual(model(s).resources,before.resources);
});

test('M16.3 move inline picture to its own paragraph retains text styles, original media and source package parts',()=>{
 const d=document(),s=new DocumentSession(d);
 s.execute(insertImageAt(s.snapshot(),'p1',4,4,makeImageResource(PNG),'picture'));
 const source=openWriterDocx(writeWriterDocx(model(s)),d.documentId,d.title),opened=new DocumentSession(source.document,{saved:true}),before=opened.snapshot();
 const p=source.document.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');
 const img=p.runs.find(run=>run.type==='image');assert.ok(img);
 const plan=moveWriterImageToOwnParagraph(before,img.id,'move');opened.execute(plan.command);
 const blocks=model(opened).sections[0]!.blocks;
 assert.deepEqual(blocks.map(b=>b.type==='paragraph'?projectParagraph(b):b.type),['Left','\uFFFC','Right','Second']);
 assert.equal(locateParagraph(opened.snapshot(),plan.paragraphId).paragraph.style?.alignment,'center');
 assert.deepEqual(locateParagraph(opened.snapshot(),plan.paragraphId).runs,[img]);
 assert.deepEqual(model(opened).resources,before.document.resources);
 assert.equal(locateParagraph(opened.snapshot(),blocks[0]!.id).runs[0]!.id,p.runs[0]!.id);
 assert.equal(locateParagraph(opened.snapshot(),blocks[2]!.id).runs[0]!.id,p.runs.at(-1)!.id);
 const a=openOpc(writeWriterDocx(model(s))),b=openOpc(saveWriterDocx(source,model(opened)));
 for(const [name,data] of a.parts)if(name!==a.mainPart)assert.deepEqual(b.parts.get(name),data,name);
 assert.deepEqual(summary(openWriterDocx(saveWriterDocx(source,model(opened)),d.documentId,d.title).document as WriterDocument),['Left','\uFFFC','Right','Second']);
 assert.throws(()=>moveWriterImageToOwnParagraph(opened.snapshot(),img.id,'already-separated'));
 assert.equal(opened.historyUsage.items,1);opened.undo();assert.deepEqual(opened.snapshot().document,before.document);
});
