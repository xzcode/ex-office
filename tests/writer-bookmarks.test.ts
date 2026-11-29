// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,writerBookmarkAnchors,patchCommand,type WriterDocument} from '@office-ex/core';
import {writeWriterDocx,openWriterDocx,saveWriterDocx,openOpc,writeZip} from '@office-ex/ooxml';
import {replaceParagraphRange,splitParagraph,joinParagraphs,replaceWriterRange,formatParagraphRange,copyWriterFragment,pasteWriterFragment,paragraphText} from '@office-ex/writer';
import {inspectForEditor,prepareWriterDocxSave,serializeDraft,parseDraft} from '@office-ex/format-service';
const enc=new TextEncoder(),dec=new TextDecoder();
const start=(id:number,name:string)=>'<w:bookmarkStart w:id="'+id+'" w:name="'+name+'"/>';
const end=(id:number)=>'<w:bookmarkEnd w:id="'+id+'"/>';
const run=(text:string)=>'<w:r><w:t>'+text+'</w:t></w:r>';
const p=(xml:string)=>'<w:p>'+xml+'</w:p>';
function fixture(body:string){
  const pkg=openOpc(writeWriterDocx(createDocument('writer','base'))),main=pkg.mainPart!,parts=new Map(pkg.parts);
  const xml=dec.decode(parts.get(main)!).replace(/(<w:body>)[\s\S]*?(<w:sectPr>)/,'$1'+body+'$2');
  parts.set(main,enc.encode(xml));return writeZip(parts);
}
const range=(a:string,b:string,start:number,end:number)=>({anchor:{paragraphId:a,offset:start},focus:{paragraphId:b,offset:end}});
test('M7.7 C body-edge bookmarks preserve names, IDs, order and source parts through edits, undo, OEX and native saves',async()=>{
  const original=fixture(p(start(7,'_Toc123')+start(8,'中文书签')+run('Alpha')+end(8))+p(run('Beta')+end(7))+p(start(9,'_GoBack')+end(9)));
  const src=openWriterDocx(original,'marks','Marks'),session=new DocumentSession(src.document,{saved:true});
  assert.equal((await inspectForEditor(original,'marks.docx','marks')).report.readOnly,false);
  const anchors=writerBookmarkAnchors(src.document);assert.deepEqual(anchors.map(x=>x.marker),[
    {edge:'start',kind:'start',id:7,name:'_Toc123'},{edge:'start',kind:'start',id:8,name:'中文书签'},{edge:'end',kind:'end',id:8},
    {edge:'end',kind:'end',id:7},{edge:'start',kind:'start',id:9,name:'_GoBack'},{edge:'start',kind:'end',id:9}
  ]);
  const [a,b]=src.document.sections[0]!.blocks.map(x=>x.id);
  assert.deepEqual(saveWriterDocx(src,src.document),original);
  const frozen=session.snapshot();assert.throws(()=>splitParagraph(frozen,a!,2,'split'),/bookmark/i);
  assert.throws(()=>joinParagraphs(frozen,a!,b!),/bookmark/i);
  assert.throws(()=>replaceWriterRange(frozen,range(a!,b!,0,2),'X','cross'),/bookmark/i);
  const copied=copyWriterFragment(frozen,range(a!,a!,0,5));assert.doesNotMatch(copied.rich,/nativeBookmarks/);
  assert.throws(()=>session.execute(patchCommand(frozen,'WRT-03',[{op:'delete',path:['sections',0,'blocks',0,'nativeBookmarks']},{op:'delete',path:['sections',0,'blocks',1,'nativeBookmarks']} ])),/bookmark/i);
  assert.equal(session.snapshot().revision,frozen.revision);
  session.execute(replaceParagraphRange(session.snapshot(),a!,0,5,'更新','edit'));
  session.execute(formatParagraphRange(session.snapshot(),a!,0,2,{bold:true},'bold'));
  const single=copyWriterFragment(session.snapshot(),range(a!,a!,0,2));
  session.execute(pasteWriterFragment(session.snapshot(),range(b!,b!,0,4),single.rich,'paste').command);
  const snapshot=session.snapshot(),model=snapshot.document as WriterDocument;
  assert.deepEqual(writerBookmarkAnchors(model),anchors);
  assert.deepEqual(parseDraft(serializeDraft(model)),model);
  const edited=prepareWriterDocxSave(serializeDraft(model),'marks',original);
  const reopen=openWriterDocx(edited,'marks','Marks');assert.deepEqual(writerBookmarkAnchors(reopen.document),anchors);
  const before=openOpc(original),after=openOpc(edited);for(const [name,bytes] of before.parts)if(name!==before.mainPart)assert.deepEqual(after.parts.get(name),bytes,name);
  const changed=new DocumentSession(reopen.document);
  changed.execute(replaceParagraphRange(changed.snapshot(),b!,0,2,'再次','second'));
  const again=prepareWriterDocxSave(serializeDraft(changed.snapshot().document),'marks',edited);
  const check=new DocumentSession(openWriterDocx(again,'marks','Marks').document);
  assert.equal(paragraphText(check.snapshot(),b!),'再次');assert.deepEqual(writerBookmarkAnchors(check.snapshot().document as WriterDocument),anchors);
  const stripped=structuredClone(model);for(const block of stripped.sections[0]!.blocks)if(block.type==='paragraph')delete block.nativeBookmarks;
  assert.throws(()=>saveWriterDocx(src,stripped),/bookmark/i);
  session.undo();session.undo();session.undo();assert.deepEqual(saveWriterDocx(src,session.snapshot().document),original);
});
test('M7.7 C interior, malformed, duplicate and column bookmark markers fail closed',()=>{
  for(const body of [
    p(run('a')+start(1,'Inside')+run('b')+end(1)),
    p(start(1,'Missing')+run('a')),
    p(end(1)+run('a')),
    p(start(1,'Duplicate')+end(1))+p(start(2,'duplicate')+end(2)),
    p('<w:bookmarkStart w:id="1" w:name="Column" w:colFirst="0" w:colLast="1"/>'+run('a')+end(1)),
  ])assert.throws(()=>openWriterDocx(fixture(body),'bad','Bad'));
});
