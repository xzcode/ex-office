// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,makeImageResource,projectParagraph,cloneData,validateDocument,type WriterDocument,type Paragraph} from '@office-ex/core';
import {insertImageAt,setWriterImageFloat,resizeInlineImage,moveWriterImageToOwnParagraph,locateParagraph,insertTableAfter,copyWriterFragment,pasteWriterFragment} from '@office-ex/writer';
import {writeWriterDocx,openWriterDocx,saveWriterDocx,openOpc,writeZip} from '@office-ex/ooxml';
import {writeLegacyDoc,inspectForEditor} from '@office-ex/format-service';
import {PNG} from './writer-image-fixture.js';
import {layoutWriter,writerSelectionBoxes,hitTestWriterPage,type FontMetrics,type WriterParagraphShaper} from '@office-ex/render';
const pt=12700;
const model=(s:DocumentSession)=>s.snapshot().document as WriterDocument;
const paragraph=(s:DocumentSession)=>model(s).sections[0]!.blocks[0] as Paragraph;
const picture=(s:DocumentSession)=>paragraph(s).runs.find(r=>r.type==='image')!;
function sample(){
 const d=createDocument('writer','m16-floating');
 d.sections[0]!.blocks=[{type:'paragraph',id:'p1',runs:[{id:'r1',type:'text',text:'Before ',style:{bold:true}},{id:'r2',type:'text',text:'after '.repeat(80),style:{italic:true}}]},{type:'paragraph',id:'p2',runs:[{id:'r3',type:'text',text:'Next'}]}];
 const s=new DocumentSession(d,{saved:true});
 s.execute(insertImageAt(s.snapshot(),'p1',7,7,makeImageResource(PNG),'photo'));
 s.execute(resizeInlineImage(s.snapshot(),'photo-image',80*pt));
 return s;
}
test('M16 floating picture uses genuine native wp:anchor with square wrap, coordinates and original image bytes',()=>{
 const s=sample(),before=s.snapshot(),img=picture(s),placement={side:'left' as const,x:20*pt,y:12*pt,gap:6*pt};
 const plan=setWriterImageFloat(before,img.id,placement);s.execute(plan.command);
 assert.equal(plan.offset,0);assert.equal(paragraph(s).runs[0]!.id,img.id);
 assert.equal(projectParagraph(paragraph(s)),'\uFFFCBefore '+'after '.repeat(80));
 assert.deepEqual(picture(s).writerFloat,placement);assert.deepEqual(model(s).resources,before.document.resources);
 const bytes=writeWriterDocx(model(s)),pkg=openOpc(bytes),xml=new TextDecoder().decode(pkg.parts.get(pkg.mainPart!)!);
 assert.match(xml,/<wp:anchor /);assert.match(xml,/<wp:wrapSquare wrapText="right"\/>/);
 assert.match(xml,/<wp:positionH relativeFrom="column"><wp:posOffset>254000<\/wp:posOffset>/);
 assert.match(xml,/<wp:positionV relativeFrom="paragraph"><wp:posOffset>152400<\/wp:posOffset>/);
 const source=openWriterDocx(bytes,model(s).documentId,model(s).title),q=new DocumentSession(source.document);
 assert.deepEqual(picture(q).writerFloat,placement);assert.deepEqual(q.snapshot().document.resources,cloneData(source.document.resources));
 assert.deepEqual(saveWriterDocx(source,source.document),bytes);
 assert.throws(()=>writeLegacyDoc(model(s)));
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M16 right float native source save and inline conversion preserve other package parts',()=>{
 const s=sample(),bytes=writeWriterDocx(model(s)),source=openWriterDocx(bytes,model(s).documentId,model(s).title),q=new DocumentSession(source.document,{saved:true});
 const img=picture(q),p={side:'right' as const,x:250*pt,y:0,gap:12*pt};
 q.execute(setWriterImageFloat(q.snapshot(),img.id,p).command);
 const updated=saveWriterDocx(source,model(q)),a=openOpc(bytes),b=openOpc(updated);
 for(const [name,data]of a.parts)if(name!==a.mainPart)assert.deepEqual(b.parts.get(name),data,name);
 const opened=openWriterDocx(updated,model(q).documentId,model(q).title),again=new DocumentSession(opened.document);
 assert.deepEqual(picture(again).writerFloat,p);
 assert.match(new TextDecoder().decode(b.parts.get(b.mainPart!)!),/<wp:wrapSquare wrapText="left"\/>/);
 again.execute(setWriterImageFloat(again.snapshot(),picture(again).id,null).command);
 const inline=saveWriterDocx(opened,model(again)),reopened=new DocumentSession(openWriterDocx(inline,model(q).documentId,model(q).title).document);
 assert.equal(picture(reopened).writerFloat,undefined);
 assert.deepEqual(model(reopened).resources,model(q).resources);
});
test('M16 floating bounds, one-anchor rule and unsupported layout flags are guarded',async()=>{
 const s=sample(),img=picture(s);
 assert.throws(()=>setWriterImageFloat(s.snapshot(),img.id,{side:'left',x:100000000,y:0,gap:0}));
 assert.throws(()=>setWriterImageFloat(s.snapshot(),img.id,{side:'right',x:0,y:0,gap:0}));
 assert.throws(()=>setWriterImageFloat(s.snapshot(),img.id,{side:'left',x:0,y:100000000,gap:0}));
 s.execute(setWriterImageFloat(s.snapshot(),img.id,{side:'left',x:0,y:0,gap:6*pt}).command);
 assert.throws(()=>resizeInlineImage(s.snapshot(),img.id,100000000));
 const invalid=cloneData(model(s)),p=invalid.sections[0]!.blocks[0] as Paragraph;
 p.runs.push(p.runs.shift()!);assert.throws(()=>validateDocument(invalid));
 const bytes=writeWriterDocx(model(s)),pkg=openOpc(bytes),enc=new TextEncoder(),dec=new TextDecoder();
 for(const change of [(s:string)=>s.replace('wrapText="right"','wrapText="bothSides"'),(s:string)=>s.replace('behindDoc="0"','behindDoc="1"'),(s:string)=>s.replace('relativeFrom="column"','relativeFrom="page"'),(s:string)=>s.replace('<wp:simplePos x="0" y="0"/>','')]){
  const parts=new Map(pkg.parts);parts.set(pkg.mainPart!,enc.encode(change(dec.decode(parts.get(pkg.mainPart!)!))));
  const malformed=writeZip(parts);
  assert.throws(()=>openWriterDocx(malformed,'protected','Protected'));
  assert.equal((await inspectForEditor(malformed,'protected.docx','protected')).report.readOnly,true);
 }
});
test('M16 floating picture can be converted to independent inline paragraph without losing payload',()=>{
 const s=sample(),img=picture(s);
 s.execute(setWriterImageFloat(s.snapshot(),img.id,{side:'left',x:0,y:0,gap:6*pt}).command);
 const before=s.snapshot(),plan=moveWriterImageToOwnParagraph(before,img.id,'own');s.execute(plan.command);
 const p=locateParagraph(s.snapshot(),plan.paragraphId).paragraph,run=p.runs[0]!;
 assert.equal(run.type,'image');assert.equal(run.id,img.id);assert.equal(run.writerFloat,undefined);
 assert.equal(p.style?.alignment,'center');assert.deepEqual(model(s).resources,before.document.resources);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});

test('M16 page layout reserves every row covered by a floating drawing before advancing to the next page',()=>{
 const s=sample(),img=picture(s);
 s.execute(setWriterImageFloat(s.snapshot(),img.id,{side:'left',x:0,y:12*pt,gap:6*pt}).command);
 const d=cloneData(model(s)),sec=d.sections[0]!;
 sec.page={width:300*pt,height:200*pt,margins:{top:10*pt,right:10*pt,bottom:10*pt,left:10*pt}};
 sec.blocks.unshift({type:'paragraph',id:'lead',runs:[{type:'text',id:'lead-run',text:'Lead'}]});
 const q=new DocumentSession(d),metrics:FontMetrics={environmentId:'m16-float-reservation',measure(text,request){return {advance:0,ascent:request.size*.8,descent:request.size*.2,actualFamily:request.family,clusterPrecision:'exact',clusters:[]};}};
 const shaper:WriterParagraphShaper={environmentId:'m16-float-native-fixture',shape(_model,p,width){
  const float=p.runs[0]?.type==='image'&&p.runs[0].writerFloat?p.runs[0]:undefined;
  const count=float?8:1,height=(p.id==='lead'?160:20)*pt;
  const lines=Array.from({length:count},(_,i)=>({paragraphId:p.id,start:i,end:i+1,x:0,y:0,width,height,baseline:height*.8,carets:[{offset:i,x:0},{offset:i+1,x:pt}],fragments:[],images:float&&i===0?[{paragraphId:p.id,imageId:float.id,resourceId:float.resourceId,x:float.writerFloat!.x,y:float.writerFloat!.y,width:float.width,height:float.height,floating:true as const}]:[],visualClusters:[],native:{originX:0,boxWidth:width,sourceTop:i*height,paragraphWidth:width}}));
  return {lines,warnings:[],spaceBefore:0,spaceAfter:0,clusters:count};
 }};
 const layout=layoutWriter(q.snapshot(),metrics,{paragraphShaper:shaper});
 assert.equal(layout.pages[0]!.images.length,0);
 const boxes=layout.pages.flatMap((page,i)=>page.images.map(image=>({page,i,image})));
 assert.equal(boxes.length,1);const {page,i,image}=boxes[0]!;
 assert.equal(i,1);assert.ok(image.y+image.height<=page.height-page.margins.bottom);
 assert.ok(writerSelectionBoxes(layout,'p1',0,1).some(b=>b.pageIndex===i&&b.x===image.x&&b.y===image.y&&b.height===image.height));
 assert.deepEqual(hitTestWriterPage(layout,i,{x:image.x+1,y:image.y+image.height-1}),{paragraphId:'p1',offset:0});
 const bad=cloneData(d);bad.sections[0]!.page.width=90*pt;assert.throws(()=>validateDocument(bad));
 const badIndent=cloneData(d);(badIndent.sections[0]!.blocks[1] as Paragraph).style={indent:24*pt};assert.throws(()=>validateDocument(badIndent));
});
