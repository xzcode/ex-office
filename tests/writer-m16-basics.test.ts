// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,projectParagraph,validateDocument,type WriterDocument} from '@office-ex/core';
import {replaceWriterRange,formatWriterRange,clearWriterCharacterFormatting,copyWriterFragment,pasteWriterFragment,type WriterRange} from '@office-ex/writer';
import {writeWriterDocx,openWriterDocx,saveWriterDocx} from '@office-ex/ooxml';
import {writeLegacyDoc} from '@office-ex/format-service';
import {writerScriptMetrics,layoutWriter,type FontMetrics} from '@office-ex/render';
import {graphemeBoundaries} from '@office-ex/contracts';
const range=(id:string,start:number,end=start):WriterRange=>({anchor:{paragraphId:id,offset:start},focus:{paragraphId:id,offset:end}});
const book=(s:DocumentSession)=>{const d=s.snapshot().document;assert.equal(d.kind,'writer');return d;};
function paragraph(s:DocumentSession,index=0){const p=book(s).sections[0]!.blocks[index]!;assert.equal(p.type,'paragraph');return p;}
function model(){const d=createDocument('writer','m16-writer'),p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');p.runs=[{type:'text',id:'r1',text:'H2O x2'}];return d;}
test('M16 direct baseline toggles keep original text, font size, undo and native DOCX roundtrip',()=>{
 const s=new DocumentSession(model(),{saved:true}),id=paragraph(s).id,before=s.snapshot();
 s.execute(formatWriterRange(before,range(id,1,2),{writerVerticalAlign:'subscript'},'sub'));
 s.execute(formatWriterRange(s.snapshot(),range(id,5,6),{writerVerticalAlign:'superscript',fontSize:18*12700},'super'));
 const p=paragraph(s);assert.equal(projectParagraph(p),'H2O x2');
 assert.equal(p.runs.find(r=>r.type==='text'&&r.text==='2')?.type,'text');
 const scripts=p.runs.filter(r=>r.type==='text'&&r.style?.writerVerticalAlign);
 assert.deepEqual(scripts.map(r=>r.type==='text'?r.style?.writerVerticalAlign:undefined),['subscript','superscript']);
 const b=writeWriterDocx(book(s)),native=openWriterDocx(b,book(s).documentId,book(s).title),next=new DocumentSession(native.document);
 assert.deepEqual(paragraph(next).runs.filter(r=>r.type==='text'&&r.style?.writerVerticalAlign).map(r=>r.type==='text'?r.style?.writerVerticalAlign:undefined),['subscript','superscript']);
 next.execute(formatWriterRange(next.snapshot(),range(paragraph(next).id,1,2),{writerVerticalAlign:'baseline'},'baseline'));
 const reopened=new DocumentSession(openWriterDocx(saveWriterDocx(native,next.snapshot().document),book(s).documentId,book(s).title).document);
 assert.equal(paragraph(reopened).runs.filter(r=>r.type==='text').find(r=>r.text==='2')?.style?.writerVerticalAlign,'baseline');
 next.execute(clearWriterCharacterFormatting(next.snapshot(),range(paragraph(next).id,5,6),'clear'));
 assert.ok(!paragraph(next).runs.some(r=>r.type==='text'&&r.style?.writerVerticalAlign==='superscript'));
 assert.throws(()=>writeLegacyDoc(book(s)));
 s.undo();s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M16 pending style formats only inserted text, preserves old run and coalesces repeated typing',()=>{
 const s=new DocumentSession(model()),id=paragraph(s).id,before=s.snapshot();
 const insert=(offset:number,text:string,style?:import('@office-ex/core').TextStyle,op='input')=>{
  const result=replaceWriterRange(s.snapshot(),range(id,offset),text,op,style);s.execute(result.command);return result.caret;
 };
 const style={bold:true,fontSize:20*12700,writerVerticalAlign:'superscript' as const};
 let caret=insert(1,'X',style,'first');assert.equal(caret.offset,2);
 const first=paragraph(s);assert.equal(projectParagraph(first),'HX2O x2');
 assert.deepEqual(first.runs.map(r=>r.type==='text'?[r.text,r.style]:[]),[['H',undefined],['X',style],['2O x2',undefined]]);
 caret=insert(caret.offset,'Y',style,'second');assert.equal(caret.offset,3);
 assert.equal(paragraph(s).runs.length,3);assert.equal(projectParagraph(paragraph(s)),'HXY2O x2');
 s.undo();s.undo();assert.deepEqual(s.snapshot().document,before.document);
 const split=replaceWriterRange(s.snapshot(),range(id,1),'\nZ','multiline',style);s.execute(split.command);
 assert.equal(projectParagraph(paragraph(s)),'H');assert.equal(projectParagraph(paragraph(s,1)),'Z2O x2');
 assert.equal(paragraph(s,1).runs[0]!.type,'text');assert.equal(paragraph(s,1).runs.filter(r=>r.type==='text')[0]?.style?.writerVerticalAlign,'superscript');
});
test('M16 formatting is retained by internal rich clipboard; baseline metrics use smaller glyph size and opposite shifts',()=>{
 const s=new DocumentSession(model()),id=paragraph(s).id;
 s.execute(formatWriterRange(s.snapshot(),range(id,1,2),{writerVerticalAlign:'subscript'},'script'));
 const content=copyWriterFragment(s.snapshot(),range(id,0,3));
 const pasted=pasteWriterFragment(s.snapshot(),range(id,6),content.rich,'paste');s.execute(pasted.command);
 assert.equal(projectParagraph(paragraph(s)),'H2O x2H2O');
 assert.equal(paragraph(s).runs.filter(r=>r.type==='text'&&r.style?.writerVerticalAlign==='subscript').length,2);
 const normal=writerScriptMetrics({fontSize:152400}),up=writerScriptMetrics({fontSize:152400,writerVerticalAlign:'superscript'}),down=writerScriptMetrics({fontSize:152400,writerVerticalAlign:'subscript'});
 assert.equal(normal.shift,0);assert.ok(up.size<normal.size&&down.size<normal.size&&up.shift>0&&down.shift<0);
 const font:FontMetrics={environmentId:'m16-font',measure(text,request){const b=graphemeBoundaries(text),clusters=b.slice(0,-1).map((start,i)=>({start,end:b[i+1]!,left:i*request.size/2,right:(i+1)*request.size/2}));return {advance:clusters.length*request.size/2,ascent:request.size*.8,descent:request.size*.2,actualFamily:request.family,clusters,clusterPrecision:'exact'};}};
 const result=layoutWriter(s.snapshot(),font),fragments=result.pages.flatMap(p=>p.lines.flatMap(l=>l.fragments));
 assert.ok(fragments.some(f=>f.style.writerVerticalAlign==='subscript'&&f.request.size===down.size));
});
test('M16 rejects invalid script and Writer-only styles in slides/defaults',()=>{
 const d=model(),p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');assert.equal(p.runs[0]!.type,'text');
 p.runs[0]!.style={writerVerticalAlign:'sideways' as never};assert.throws(()=>validateDocument(d));
 const slides=createDocument('slides','m16-slides');slides.defaultTextStyle.writerVerticalAlign='superscript';assert.throws(()=>validateDocument(slides));
});
