// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,cloneData,writerEffectiveStyle,resolveTextStyle,validateWriterAuthoredStyle,type WriterDocument,type Paragraph} from '@office-ex/core';
import {createWriterStyleFromSelection,applyWriterParagraphStyle,setCharacterNamedStyle,formatWriterRange,locateParagraph,type WriterRange} from '@office-ex/writer';
import {writeWriterDocx,openWriterDocx,saveWriterDocx,openOpc,writeZip} from '@office-ex/ooxml';
import {writeLegacyDoc} from '@office-ex/format-service';
import {styledFixture,alterPart} from './writer-styled-fixture.js';
const range=(id:string,start=0,end=start):WriterRange=>({anchor:{paragraphId:id,offset:start},focus:{paragraphId:id,offset:end}});
const model=(s:DocumentSession)=>s.snapshot().document as WriterDocument;
const para=(s:DocumentSession,i=0)=>model(s).sections[0]!.blocks[i] as Paragraph;
const red={kind:'rgba',red:190,green:28,blue:28,alpha:255} as const;
function document(){
 const d=createDocument('writer','m164');
 d.sections[0]!.blocks=[
  {id:'p1',type:'paragraph',style:{alignment:'center',spaceAfter:76200},runs:[{id:'r1',type:'text',text:'Title',style:{fontFamily:'Arial',fontSize:304800,bold:true,color:red,writerStrike:true}}]},
  {id:'p2',type:'paragraph',runs:[{id:'r2',type:'text',text:'Body'}]},
  {id:'p3',type:'paragraph',runs:[{id:'r3',type:'text',text:'More'}]}];
 return d;
}
test('M16.4 create reusable paragraph style from first selected text, apply and roundtrip fresh DOCX with native styles/defaults',()=>{
 const s=new DocumentSession(document(),{saved:true}),before=s.snapshot(),id='OexStyle-Title';
 s.execute(createWriterStyleFromSelection(before,range('p1',0,5),id,'My title','paragraph'));
 const style=model(s).styles[id]!;
 assert.equal(style.name,'My title');assert.equal(style.properties.fontSize,304800);assert.equal(style.properties.alignment,'center');assert.deepEqual(style.properties.color,red);
 assert.deepEqual(style.toggles,['bold']);assert.equal(style.properties.writerStrike,undefined);
 assert.deepEqual(model(s).sections,before.document.kind==='writer'?before.document.sections:[]);
 s.execute(applyWriterParagraphStyle(s.snapshot(),range('p2',0,4),id,true));
 assert.equal(writerEffectiveStyle(model(s),para(s,1)).fontSize,304800);
 const bytes=writeWriterDocx(model(s)),pkg=openOpc(bytes),source=openWriterDocx(bytes,model(s).documentId,model(s).title),q=new DocumentSession(source.document);
 assert.deepEqual(cloneData(source.document.styles[id]),style);assert.deepEqual(source.document.defaultTextStyle,model(s).defaultTextStyle);
 assert.equal(para(q,1).styleId,id);assert.equal(writerEffectiveStyle(model(q),para(q,1)).bold,true);
 const rel=pkg.relationships.get(pkg.mainPart!)!.find(r=>r.type.endsWith('/styles'));assert.ok(rel?.targetPart);
 const xml=new TextDecoder().decode(pkg.parts.get(rel.targetPart)!);
 assert.match(xml,/<w:style w:type="paragraph" w:styleId="OexStyle-Title" w:customStyle="1">/);assert.match(xml,/<w:docDefaults>/);
 assert.deepEqual(saveWriterDocx(source,source.document),bytes);
 assert.throws(()=>writeLegacyDoc(model(s)));
 s.undo();s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M16.4 character style contains no paragraph properties and can be reused on another selected run',()=>{
 const s=new DocumentSession(document()),id='OexStyle-Accent';
 s.execute(createWriterStyleFromSelection(s.snapshot(),range('p1',0,5),id,'My accent','character'));
 const style=model(s).styles[id]!;assert.equal(style.properties.alignment,undefined);assert.equal(style.properties.spaceAfter,undefined);
 s.execute(setCharacterNamedStyle(s.snapshot(),'p2',0,4,id,'apply'));
 const source=openWriterDocx(writeWriterDocx(model(s)),model(s).documentId,model(s).title),q=new DocumentSession(source.document);
 const run=para(q,1).runs[0]!;assert.equal(run.type,'text');
 assert.equal(run.styleId,id);
 const effective=resolveTextStyle(writerEffectiveStyle(model(q),para(q,1)),model(q).styles,[id],run.style??{}).style;
 assert.equal(effective.fontSize,304800);assert.deepEqual(effective.color,red);assert.equal(effective.bold,true);
});
test('M16.4 new custom style in an existing styled Word package preserves opaque source definitions and unrelated package parts',()=>{
 const bytes=styledFixture(),source=openWriterDocx(bytes,'m164-source','Styled'),s=new DocumentSession(source.document,{saved:true}),before=s.snapshot(),id='OexStyle-MyHeading';
 s.execute(createWriterStyleFromSelection(before,range(para(s).id,0,6),id,'My heading','paragraph'));
 s.execute(applyWriterParagraphStyle(s.snapshot(),range(para(s,1).id,0,3),id,true));
 const output=saveWriterDocx(source,model(s)),a=openOpc(bytes),b=openOpc(output);
 for(const [path,data]of a.parts)if(path!==a.mainPart&&path!=='word/styles.xml')assert.deepEqual(b.parts.get(path),data,path);
 const xml=new TextDecoder().decode(b.parts.get('word/styles.xml')!);
 assert.match(xml,/w:styleId="UnusedList"/);assert.match(xml,/w:styleId="UnusableChild"/);assert.match(xml,/w:styleId="OexStyle-MyHeading"/);
 const reopened=openWriterDocx(output,'m164-source','Styled');
 for(const [key,style]of Object.entries(source.document.styles))assert.deepEqual(cloneData(reopened.document.styles[key]),cloneData(style));
 assert.equal(reopened.document.sections[0]!.blocks[1]!.type,'paragraph');
 assert.equal((reopened.document.sections[0]!.blocks[1] as Paragraph).styleId,id);
 assert.deepEqual(saveWriterDocx(reopened,reopened.document),output);
 const mutated=cloneData(model(s));mutated.styles.Normal!.properties.fontSize=254000;assert.throws(()=>saveWriterDocx(source,mutated));
});
test('M16.4 first native style can be appended to a style-less original without rewriting unrelated source parts',()=>{
 const d=document(),bytes=writeWriterDocx(d),source=openWriterDocx(bytes,d.documentId,d.title),s=new DocumentSession(source.document);
 s.execute(createWriterStyleFromSelection(s.snapshot(),range(para(s).id,0,3),'OexStyle-New','New','paragraph'));
 const output=saveWriterDocx(source,model(s)),reopened=openWriterDocx(output,d.documentId,d.title);
 assert.ok(reopened.document.styles['OexStyle-New']);assert.deepEqual(reopened.document.defaultTextStyle,source.document.defaultTextStyle);
 const a=openOpc(bytes),b=openOpc(output);
 assert.deepEqual(a.parts.get('_rels/.rels'),b.parts.get('_rels/.rels'));
 assert.deepEqual(a.parts.get(a.mainPart!),b.parts.get(b.mainPart!));
});
test('M16.4 duplicate names, invalid identity, unsupported native properties and opaque source ID collision are rejected',()=>{
 const s=new DocumentSession(document());
 s.execute(createWriterStyleFromSelection(s.snapshot(),range('p1',0,5),'OexStyle-A','My Style','paragraph'));
 assert.throws(()=>createWriterStyleFromSelection(s.snapshot(),range('p2'),'OexStyle-B','my style','character'));
 assert.throws(()=>createWriterStyleFromSelection(s.snapshot(),range('p2'),'OexStyle-A','Other','paragraph'));
 assert.throws(()=>createWriterStyleFromSelection(s.snapshot(),range('p2'),'Normal','Other','paragraph'));
 assert.throws(()=>validateWriterAuthoredStyle({id:'OexStyle-invalid',name:'Bad',kind:'paragraph',properties:{writerHighlight:'yellow'}}));
 assert.throws(()=>validateWriterAuthoredStyle({id:'OexStyle-invalid',name:'Bad',kind:'character',properties:{alignment:'center'}}));
 const source=openWriterDocx(alterPart(styledFixture(),'word/styles.xml',xml=>xml.replace('w:styleId="UnusedList"','w:styleId="OexStyle-Opaque"')),'collision','Collision'),q=new DocumentSession(source.document);
 q.execute(createWriterStyleFromSelection(q.snapshot(),range(para(q).id),'OexStyle-Opaque','New style','paragraph'));
 assert.throws(()=>saveWriterDocx(source,model(q)));
});
test('M16.4 a still-live fresh model can add its first native style after saving a minimal DOCX',()=>{
 const d=document(),s=new DocumentSession(d),source=openWriterDocx(writeWriterDocx(d),d.documentId,d.title);
 // A still-live fresh model retains its defaults; a minimal DOCX did not
 // contain a styles part and its reader exposes only direct run properties.
 assert.notDeepEqual(source.document.defaultTextStyle,model(s).defaultTextStyle);
 s.execute(createWriterStyleFromSelection(s.snapshot(),range('p1',0,5),'OexStyle-AfterSave','After save','paragraph'));
 s.execute(applyWriterParagraphStyle(s.snapshot(),range('p2',0,4),'OexStyle-AfterSave',true));
 const reopened=openWriterDocx(saveWriterDocx(source,model(s)),d.documentId,d.title);
 assert.deepEqual(reopened.document.defaultTextStyle,model(s).defaultTextStyle);
 assert.equal((reopened.document.sections[0]!.blocks[1] as Paragraph).styleId,'OexStyle-AfterSave');
});
