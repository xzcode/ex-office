// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,projectParagraph,literalTextMatches,type WriterDocument,type SlidesDocument} from '@office-ex/core';
import {findWriterText,replaceWriterText} from '@office-ex/writer';
import {findPresentationText,replacePresentationText,shapeText} from '@office-ex/slides';
import {writeWriterDocx,openWriterDocx,writeSlidesPptx,openSlidesPptx} from '@office-ex/ooxml';
const next=()=>{let n=0;return()=> 'm9-run-'+(++n);};
test('Literal, case-aware grapheme search never matches half a user-perceived character',()=>{
 assert.deepEqual(literalTextMatches('a*a*A',{query:'*'}),[{start:1,end:2},{start:3,end:4}]);
 assert.equal(literalTextMatches('aA',{query:'a',matchCase:true}).length,1);
 assert.equal(literalTextMatches('e\u0301',{query:'e'}).length,0);
});
test('Writer cross-run and disjoint find/replace preserves formatting, one undo and native DOCX roundtrip',()=>{
 const doc=createDocument('writer','m9-writer');doc.sections[0]!.blocks=[{type:'paragraph',id:'p1',runs:[{id:'r1',type:'text',text:'Al',style:{bold:true}},{id:'r2',type:'text',text:'pha KEEP ',style:{italic:true}},{id:'r3',type:'text',text:'ALPHA',style:{underline:true}}]},{type:'paragraph',id:'p2',runs:[{id:'r4',type:'text',text:'alpha'}]}];
 const s=new DocumentSession(doc),before=s.snapshot();const hits=findWriterText(before,{query:'alpha'});assert.equal(hits.length,3);
 const plan=replaceWriterText(before,{query:'alpha'},'Beta',next());assert.equal(plan.changed,3);assert.ok(plan.command);s.execute(plan.command);
 const out=s.snapshot().document as WriterDocument,p=out.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');
 assert.equal(projectParagraph(p),'Beta KEEP Beta');assert.ok(p.runs.some(r=>r.type==='text'&&r.text.includes(' KEEP ')&&r.style?.italic));assert.ok(p.runs.some(r=>r.type==='text'&&r.text==='Beta'&&r.style?.underline));
 assert.equal(s.historyUsage.items,1);s.undo();assert.deepEqual(s.snapshot().document,before.document);s.redo();
 const back=openWriterDocx(writeWriterDocx(s.snapshot().document),doc.documentId,doc.title).document;
 assert.equal(findWriterText({document:back,revision:0,contentId:''},{query:'Beta'}).length,3);
});
test('Presentation search moves between slides and updates all text objects atomically',()=>{
 const d=createDocument('slides','m9-slides'),g={x:100000,y:100000,width:2500000,height:1000000,rotation:0};
 d.slides[0]!.shapes=[{type:'text',id:'a',geometry:g,runs:[{id:'r1',type:'text',text:'Alpha',style:{bold:true}},{id:'r2',type:'text',text:' keep alpha',style:{italic:true}}]}];
 d.slides.push({id:'slide-2',background:{kind:'rgba',red:255,green:255,blue:255,alpha:255},shapes:[{type:'text',id:'b',geometry:g,runs:[{id:'r3',type:'text',text:'ALPHA'}]}]});
 const s=new DocumentSession(d),before=s.snapshot(),hits=findPresentationText(before,{query:'alpha'});assert.deepEqual(hits.map(h=>h.location),[1,1,2]);
 const plan=replacePresentationText(before,{query:'alpha'},'Beta',next());assert.ok(plan.command);s.execute(plan.command);
 const model=s.snapshot().document as SlidesDocument;
 assert.equal(shapeText(model.slides[0]!.shapes[0]!),'Beta keep Beta');assert.equal(shapeText(model.slides[1]!.shapes[0]!),'Beta');
 assert.equal(s.historyUsage.items,1);s.undo();assert.deepEqual(s.snapshot().document,before.document);s.redo();
 const back=openSlidesPptx(writeSlidesPptx(model),d.documentId,d.title).document;
 assert.equal(findPresentationText({document:back,revision:0,contentId:''},{query:'Beta'}).length,3);
});
