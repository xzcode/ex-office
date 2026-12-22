// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,projectParagraph,validateDocument,type WriterDocument} from '@office-ex/core';
import {formatWriterRange,replaceWriterRange,clearWriterCharacterFormatting,copyWriterFragment,pasteWriterFragment,setWriterParagraphMetrics,type WriterRange} from '@office-ex/writer';
import {writeWriterDocx,openWriterDocx,saveWriterDocx} from '@office-ex/ooxml';
import {writeLegacyDoc,openLegacyDoc} from '@office-ex/format-service';
const range=(a:string,start:number,b:string,end:number):WriterRange=>({anchor:{paragraphId:a,offset:start},focus:{paragraphId:b,offset:end}});
function document(){const d=createDocument('writer','m162');d.sections[0]!.blocks=[{id:'p1',type:'paragraph',runs:[{id:'r1',type:'text',text:'ABCD'}]},{id:'p2',type:'paragraph',runs:[{id:'r2',type:'text',text:'EFGH'}]},{id:'p3',type:'paragraph',runs:[{id:'r3',type:'text',text:'IJKL'}]}];return d;}
function para(s:DocumentSession,index=0){const d=s.snapshot().document;assert.equal(d.kind,'writer');const p=d.sections[0]!.blocks[index]!;assert.equal(p.type,'paragraph');return p;}
function runs(s:DocumentSession,index=0){return para(s,index).runs.filter(r=>r.type==='text');}
test('M16.2 all four extended underline variants survive native DOCX and rich copy/paste',()=>{
 const d=document(),s=new DocumentSession(d,{saved:true}),initial=s.snapshot();
 for(const [i,style] of (['double','dotted','dash','wave'] as const).entries())s.execute(formatWriterRange(s.snapshot(),range('p1',i,'p1',i+1),{underline:true,writerUnderlineStyle:style},'under-'+i));
 assert.deepEqual(runs(s).map(r=>r.style?.writerUnderlineStyle),['double','dotted','dash','wave']);
 assert.equal(projectParagraph(para(s)),'ABCD');
 const saved=s.snapshot().document as WriterDocument,source=openWriterDocx(writeWriterDocx(saved),d.documentId,d.title),reopened=new DocumentSession(source.document);
 assert.deepEqual(runs(reopened).map(r=>r.style?.writerUnderlineStyle),['double','dotted','dash','wave']);
 const id=para(reopened).id,clip=copyWriterFragment(reopened.snapshot(),range(id,0,id,4));
 const target=para(reopened,1).id;
 reopened.execute(pasteWriterFragment(reopened.snapshot(),range(target,0,target,4),clip.rich,'paste').command);
 assert.equal(projectParagraph(para(reopened,1)),'ABCD');
 assert.deepEqual(runs(reopened,1).map(r=>r.style?.writerUnderlineStyle),['double','dotted','dash','wave']);
 assert.throws(()=>writeLegacyDoc(saved));
 for(let i=0;i<4;i++)s.undo();
 assert.deepEqual(s.snapshot().document,initial.document);
});
test('M16.2 switching to single/none and clearing formatting remove extended styles',()=>{
 const d=document(),source=openWriterDocx(writeWriterDocx(d),d.documentId,d.title),s=new DocumentSession(source.document),id=para(s).id;
 s.execute(formatWriterRange(s.snapshot(),range(id,0,id,4),{underline:true,writerUnderlineStyle:'double'},'double'));
 s.execute(formatWriterRange(s.snapshot(),range(id,0,id,1),{underline:true},'single'));
 s.execute(formatWriterRange(s.snapshot(),range(id,1,id,2),{underline:false},'off'));
 s.execute(clearWriterCharacterFormatting(s.snapshot(),range(id,2,id,3),'clear'));
 const saved=new DocumentSession(openWriterDocx(saveWriterDocx(source,s.snapshot().document),d.documentId,d.title).document);
 assert.deepEqual(runs(saved).map(r=>[r.text,r.style?.underline,r.style?.writerUnderlineStyle]),[['A',true,undefined],['B',false,undefined],['C',undefined,undefined],['D',true,'double']]);
});
test('M16.2 pending style remains confined to typed text, including reset to single',()=>{
 const s=new DocumentSession(document());
 s.execute(formatWriterRange(s.snapshot(),range('p1',0,'p1',4),{underline:true,writerUnderlineStyle:'wave'},'wave'));
 s.execute(replaceWriterRange(s.snapshot(),range('p1',2,'p1',2),'X','typed',{underline:true}).command);
 assert.deepEqual(runs(s).map(r=>[r.text,r.style?.writerUnderlineStyle]),[['AB','wave'],['X',undefined],['CD','wave']]);
});
test('M16.2 extended underline cannot be set on non-Writer styles or disabled underlines',()=>{
 const d=document(),p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');assert.equal(p.runs[0]!.type,'text');
 p.runs[0]!.style={underline:false,writerUnderlineStyle:'double'};assert.throws(()=>validateDocument(d));
 p.runs[0]!.style={underline:true,writerUnderlineStyle:'unsupported' as never};assert.throws(()=>validateDocument(d));
 const slides=createDocument('slides','not-writer');slides.defaultTextStyle={underline:true,writerUnderlineStyle:'wave'};assert.throws(()=>validateDocument(slides));
});
test('M16.2 range paragraph metrics are atomic, exclude the next paragraph at zero, and preserve DOC and DOCX',()=>{
 const d=document(),s=new DocumentSession(d,{saved:true}),before=s.snapshot();
 s.execute(setWriterParagraphMetrics(before,range('p3',0,'p1',1),{indent:12700*12,spaceBefore:12700*6,spaceAfter:12700*8}));
 assert.equal(s.historyUsage.items,1);
 for(const p of [para(s,0),para(s,1)])assert.deepEqual(p.style,{indent:152400,spaceBefore:76200,spaceAfter:101600});
 assert.equal(para(s,2).style,undefined);
 const saved=s.snapshot().document as WriterDocument;
 for(const opened of [openWriterDocx(writeWriterDocx(saved),d.documentId,d.title),openLegacyDoc(writeLegacyDoc(saved),d.documentId,d.title)]){
  const roundtrip=new DocumentSession(opened.document);
  for(const p of [para(roundtrip,0),para(roundtrip,1)]){assert.equal(p.style?.indent,152400);assert.equal(p.style?.spaceBefore,76200);assert.equal(p.style?.spaceAfter,101600);}
 }
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
