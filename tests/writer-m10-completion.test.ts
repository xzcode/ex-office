// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,projectParagraph,makeImageResource,type WriterDocument,type Paragraph,type Table} from '@office-ex/core';
import {writerOutline,setWriterOutlineLevel,applyWriterParagraphStyle,stepWriterFontSize,setWriterParagraphFormatting,setWriterPages,splitWriterSectionAfter,setWriterPageStory,linkWriterPageStory,clearWriterPageStory,effectivePageStory,setWriterPageNumberStart,formatWriterRange,clearWriterCharacterFormatting,insertTableAfter,setWriterTableWidth,distributeWriterTableColumns,setWriterTablePadding,resizeTableColumn,insertImageAfter,resizeInlineImageHeight,fitWriterImage,type WriterRange} from '@office-ex/writer';
import {openWriterDocx,writeWriterDocx,saveWriterDocx,openOpc} from '@office-ex/ooxml';
import {writeLegacyDoc,openLegacyDoc} from '@office-ex/format-service';
import {EMU_PER_POINT,EMU_PER_TWIP} from '@office-ex/contracts';
import {PNG} from './writer-image-fixture.js';

const pt=EMU_PER_POINT,tw=EMU_PER_TWIP;
const range=(a:string,start:number,b=a,end=start):WriterRange=>({anchor:{paragraphId:a,offset:start},focus:{paragraphId:b,offset:end}});
function doc(s:DocumentSession){const d=s.snapshot().document;assert.equal(d.kind,'writer');return d;}
function fixture(){
 const d=createDocument('writer','m10-complete');
 d.defaultTextStyle={fontFamily:'Arial',fontSize:12*pt};
 d.sections[0]!.page={width:12240*tw,height:15840*tw,margins:{top:1440*tw,right:1440*tw,bottom:1440*tw,left:1440*tw}};
 d.sections[0]!.blocks=[
  {type:'paragraph',id:'p1',runs:[{type:'text',id:'r1',text:'Alpha',style:{fontSize:12*pt}},{type:'text',id:'r2',text:' beta',style:{fontSize:20*pt,bold:true}}]},
  {type:'paragraph',id:'p2',runs:[{type:'text',id:'r3',text:'Second'}],style:{spaceAfter:12*pt}},
  {type:'paragraph',id:'p3',runs:[{type:'text',id:'r4',text:'Body'}]}
 ];
 return new DocumentSession(d,{saved:true});
}
function p(s:DocumentSession,i=0,section=0){const q=doc(s).sections[section]!.blocks[i]!;assert.equal(q.type,'paragraph');return q;}
function table(s:DocumentSession){const t=doc(s).sections.flatMap(s=>s.blocks).find(x=>x.type==='table');assert.ok(t?.type==='table');return t;}
function image(s:DocumentSession){const i=doc(s).sections.flatMap(s=>s.blocks).flatMap(b=>b.type==='paragraph'?b.runs:[]).find(r=>r.type==='image');assert.ok(i?.type==='image');return i;}
const total=(t:ReturnType<typeof table>)=>t.columnWidths.reduce((a,b)=>a+b,0);

test('M10.2 direct and inherited outline levels and existing styles apply atomically; native headings reopen',()=>{
 const s=fixture(),before=s.snapshot();
 s.execute(setWriterOutlineLevel(before,range('p1',0,'p2',6),0));
 assert.deepEqual(writerOutline(s.snapshot()).map(h=>[h.paragraphId,h.level,h.text]),[['p1',1,'Alpha beta'],['p2',1,'Second']]);
 s.execute(setWriterOutlineLevel(s.snapshot(),range('p2',0),1));s.execute(setWriterOutlineLevel(s.snapshot(),range('p1',0),9));
 assert.deepEqual(writerOutline(s.snapshot()).map(h=>[h.paragraphId,h.level]),[['p2',2]]);
 const d=doc(s),read=openWriterDocx(writeWriterDocx(d),d.documentId,d.title).document;
 assert.deepEqual(writerOutline({document:read,revision:0,contentId:''}).map(h=>[h.level,h.text]),[[2,'Second']]);
 s.undo();s.undo();s.undo();assert.deepEqual(s.snapshot().document,before.document);
 const styled=structuredClone(before.document) as WriterDocument;
 styled.styles['heading-existing']={id:'heading-existing',name:'Heading 1',kind:'paragraph',properties:{outlineLevel:0,spaceAfter:6*pt}};
 const ss=new DocumentSession(styled);ss.execute(applyWriterParagraphStyle(ss.snapshot(),range('p1',0,'p2',6),'heading-existing',true));
 assert.equal(p(ss,1).style,undefined);assert.equal(p(ss,1).styleId,'heading-existing');
 assert.equal(writerOutline(ss.snapshot()).length,2);assert.equal(ss.historyUsage.items,1);
 assert.deepEqual(doc(ss).styles,styled.styles);
 assert.throws(()=>applyWriterParagraphStyle(ss.snapshot(),range('p1',0),'missing'));
});

test('M10.3 multi-section page settings, numbering and header inheritance preserve content and undo',()=>{
 const s=fixture();s.execute(splitWriterSectionAfter(s.snapshot(),'p2','section-op').command);
 const [one,two]=doc(s).sections.map(sec=>sec.id);
 s.execute(setWriterPageStory(s.snapshot(),one!,'header',{text:'First header',alignment:'center'},'head-first'));
 s.execute(setWriterPageStory(s.snapshot(),two!,'header',{text:'Second header'},'head-second'));
 s.execute(setWriterPageNumberStart(s.snapshot(),two!,7));
 const before=s.snapshot(),old=doc(s).sections[0]!.page;
 const page={...old,margins:{top:720*tw,right:720*tw,bottom:720*tw,left:720*tw}};
 s.execute(setWriterPages(before,[one!,two!],page));
 assert.deepEqual(doc(s).sections.map(v=>v.page),[page,page]);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);s.redo();
 s.execute(linkWriterPageStory(s.snapshot(),two!,'header','default'));
 let model=doc(s),id=effectivePageStory(model,two!,'header');
 assert.equal(model.pageStories?.[id!]?.text,'First header');
 s.execute(clearWriterPageStory(s.snapshot(),two!,'header','default','empty-second'));
 model=doc(s);id=effectivePageStory(model,two!,'header');assert.equal(model.pageStories?.[id!]?.text,'');
 assert.equal(model.pageStories?.[effectivePageStory(model,one!,'header')!]?.text,'First header');
 const bytes=writeWriterDocx(model),read=openWriterDocx(bytes,model.documentId,model.title).document;
 assert.equal(read.sections[1]!.pageNumberStart,7);
 assert.equal(read.pageStories?.[effectivePageStory(read,read.sections[1]!.id,'header')!]?.text,'');
 assert.deepEqual(read.sections[0]!.page,page);
 assert.throws(()=>linkWriterPageStory(s.snapshot(),one!,'header','default'));
 const unchanged=s.snapshot();assert.throws(()=>setWriterPages(unchanged,[one!,two!],{...page,margins:{...page.margins,top:0}}));assert.deepEqual(s.snapshot(),unchanged);
});

test('M10.4 font steps preserve mixed sizes, highlight native DOCX and exact/minimum spacing roundtrip',()=>{
 const s=fixture(),before=s.snapshot(),all=range('p1',0,'p1',10);
 s.execute(stepWriterFontSize(before,all,'grow','font-grow'));
 assert.deepEqual(p(s).runs.filter(r=>r.type==='text').map(r=>r.style?.fontSize),[14*pt,22*pt]);
 s.execute(formatWriterRange(s.snapshot(),range('p1',0,'p1',5),{writerHighlight:'yellow'},'highlight'));
 s.execute(setWriterParagraphFormatting(s.snapshot(),range('p1',0,'p2',6),{lineHeight:24*pt}));
 s.execute(setWriterParagraphFormatting(s.snapshot(),range('p2',0),{minLineHeight:18*pt}));
 const d=doc(s),bytes=writeWriterDocx(d),source=openWriterDocx(bytes,d.documentId,d.title);
 assert.equal((source.document.sections[0]!.blocks[0] as Paragraph).runs[0]!.type,'text');
 assert.equal((source.document.sections[0]!.blocks[0] as Paragraph).style?.lineHeight,24*pt);
 assert.equal((source.document.sections[0]!.blocks[1] as Paragraph).style?.minLineHeight,18*pt);
 const q=new DocumentSession(source.document);
 assert.equal(p(q).runs.filter(r=>r.type==='text').find(r=>r.text==='Alpha')?.style?.writerHighlight,'yellow');
 q.execute(formatWriterRange(q.snapshot(),range(p(q).id,0,p(q).id,5),{writerHighlight:'none'},'no-highlight'));
 const reopened=new DocumentSession(openWriterDocx(saveWriterDocx(source,q.snapshot().document),d.documentId,d.title).document);
 assert.equal(p(reopened).runs.filter(r=>r.type==='text').find(r=>r.text==='Alpha')?.style?.writerHighlight,'none');
 q.execute(clearWriterCharacterFormatting(q.snapshot(),range(p(q).id,0,p(q).id,5),'clear'));
 assert.equal(p(q).runs.filter(r=>r.type==='text').find(r=>r.text==='Alpha')?.style?.writerHighlight,undefined);
 assert.throws(()=>writeLegacyDoc(d));
 s.undo();s.undo();s.undo();
 assert.equal(p(s).runs[0]!.type,'text');
});

test('M10.5 table width/distribution/padding and image height/fit preserve contents and source media',()=>{
 const s=fixture();s.execute(insertTableAfter(s.snapshot(),'p2',2,3,'new-table'));
 const id=table(s).id;const initial=total(table(s));s.execute(resizeTableColumn(s.snapshot(),id,0,table(s).columnWidths[0]!+200*tw));
 const before=s.snapshot(),ids=table(s).rows.flatMap(r=>r.cells.map(c=>c.id));
 s.execute(distributeWriterTableColumns(before,id));
 assert.equal(total(table(s)),initial);assert.ok(Math.max(...table(s).columnWidths)-Math.min(...table(s).columnWidths)<=tw);
 s.execute(setWriterTableWidth(s.snapshot(),id,7200*tw));assert.equal(total(table(s)),7200*tw);
 s.execute(setWriterTablePadding(s.snapshot(),id,{top:120*tw,right:150*tw,bottom:120*tw,left:150*tw}));
 assert.deepEqual(table(s).rows.flatMap(r=>r.cells.map(c=>c.id)),ids);
 const invalid=s.snapshot();assert.throws(()=>setWriterTablePadding(invalid,id,{top:120*tw,right:8000*tw,bottom:120*tw,left:150*tw}));assert.deepEqual(s.snapshot(),invalid);
 s.execute(insertImageAfter(s.snapshot(),'p1',makeImageResource(PNG),'picture'));
 const img=image(s).id,resources=doc(s).resources;
 s.execute(resizeInlineImageHeight(s.snapshot(),img,60*pt));assert.equal(image(s).height,60*pt);assert.equal(image(s).width,80*pt);
 s.execute(fitWriterImage(s.snapshot(),img,'fit'));assert.ok(image(s).width>80*pt);
 s.execute(fitWriterImage(s.snapshot(),img,'original'));assert.equal(image(s).width,8*9525);assert.equal(image(s).height,6*9525);
 assert.deepEqual(doc(s).resources,resources);
 const model=doc(s),source=writeWriterDocx(model),read=new DocumentSession(openWriterDocx(source,model.documentId,model.title).document);
 assert.equal(total(table(read)),7200*tw);assert.deepEqual(table(read).cellPadding,table(s).cellPadding);assert.deepEqual(doc(read).resources,resources);
 const q=read.snapshot(),native=openWriterDocx(source,model.documentId,model.title);read.execute(distributeWriterTableColumns(q,table(read).id));
 const output=saveWriterDocx(native,read.snapshot().document),a=openOpc(source),b=openOpc(output);for(const [path,bytes]of a.parts)if(path!==a.mainPart)assert.deepEqual(b.parts.get(path),bytes);
});
