// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,DEFAULT_SLIDE_TABLE_STYLE,type SheetsDocument,type SlidesDocument,type SlideTableData} from '@office-ex/core';
import {readCfb,writeCfb} from '@office-ex/cfb';
import {openLegacyXls,writeLegacyXls,saveLegacyXls,inspectForEditor,prepareSheetsSave,serializeDraft} from '@office-ex/format-service';
import {writeSlidesPptx,openSlidesPptx,saveSlidesPptx,openOpc} from '@office-ex/ooxml';
import {setCellDiagonalBorder} from '@office-ex/sheets';
import {setSlideTableCellText,editSlideTableGrid,replaceSlideTable,slideTableCellParagraphs} from '@office-ex/slides';
import {legacyBorderFixture,legacyLines,rgb} from './m78c-m79c-fixture.js';
test('M7.8 C BIFF8 diagonal and all independent border fields roundtrip with formula caches and exact no-edit copies',async()=>{
 const d=legacyBorderFixture(),bytes=writeLegacyXls(d),source=openLegacyXls(bytes,d.documentId,d.title);
 assert.equal((await inspectForEditor(bytes,'borders.xls',d.documentId)).report.readOnly,false);
 for(const [i,line] of legacyLines.entries()){
  const key=(i+1)+':1',actual=source.document.sheets[0]!.cells[key]!,expected=d.sheets[0]!.cells[key]!;
  assert.equal(actual.style?.diagonalBorder?.line,line);assert.deepEqual(actual.style,expected.style);
 }
 assert.deepEqual(saveLegacyXls(bytes,source.document),bytes);
 assert.ok(source.cachedValues.some(([key,v])=>key==='sheet-1!1:2'&&v.kind==='number'&&v.value===91));
 const s=new DocumentSession(source.document,{saved:true}),sheet=source.document.sheets[0]!;
 s.execute(setCellDiagonalBorder(s.snapshot(),sheet.id,{row:1,column:1,rowCount:1,columnCount:1},null));
 s.execute(setCellDiagonalBorder(s.snapshot(),sheet.id,{row:1,column:2,rowCount:1,columnCount:1},{line:'mediumDashDotDot',color:rgb(22,88,144),up:true,down:true}));
 const edited=prepareSheetsSave('xls',serializeDraft(s.snapshot().document),d.documentId,bytes);
 const after=openLegacyXls(edited,d.documentId,d.title),cells=after.document.sheets[0]!.cells;
 assert.equal(cells['1:1']!.style?.diagonalBorder,undefined);assert.deepEqual(cells['1:1']!.style?.borderEdges,sheet.cells['1:1']!.style?.borderEdges);
 assert.equal(cells['1:2']!.style?.diagonalBorder?.line,'mediumDashDotDot');assert.deepEqual(cells['1:2']!.style?.border,sheet.cells['1:2']!.style?.border);
 assert.ok(after.cachedValues.some(([key,v])=>key==='sheet-1!1:2'&&v.kind==='number'&&v.value===91));
 s.undo();s.undo();assert.deepEqual(s.snapshot().document,source.document);
 // Flip a reserved XF extension bit in a source cell format. The exact
 // reconstruction gate must continue to reject fields not represented.
 const cfb=readCfb(bytes),stream=cfb.entries[0]!;if(stream.type!=='stream')throw Error();
 const damaged=Uint8Array.from(stream.data),view=new DataView(damaged.buffer);let count=0,found=false;
 for(let at=0;at<damaged.length;){const type=view.getUint16(at,true),len=view.getUint16(at+2,true);if(type===0xe0&&count++===17){view.setUint32(at+4+14,view.getUint32(at+4+14,true)|0x02000000,true);found=true;break;}at+=4+len;}
 assert.equal(found,true);assert.throws(()=>openLegacyXls(writeCfb({entries:[{...stream,data:damaged}]}),d.documentId,d.title),/lossless closed BIFF8/);
});
function richFixture():SlidesDocument{
 const d=createDocument('slides','rich-paragraphs'),table:SlideTableData={columnWidths:[1500000,1500000],rowHeights:[900000,900000],styleId:DEFAULT_SLIDE_TABLE_STYLE,cells:[['A😀BC\n中文\nKeep','Other'],['','']],formats:{'0:0':{fill:rgb(230,230,230),richText:[
 {alignment:'center',runs:[{text:'A😀',style:{bold:true,color:rgb(30,50,70)}},{text:'BC',style:{italic:true}}],endStyle:{fontSize:228600}},
 {alignment:'end',runs:[{text:'中文',style:{underline:true,fontSize:190500}}],endStyle:{fontSize:190500}},
 {runs:[{text:'Keep',style:{color:rgb(140,20,40)}}]}
 ]},'0:1':{textStyle:{fontSize:254000,italic:true},alignment:'end'}}};
 d.slides[0]!.shapes=[{id:'table',type:'table',geometry:{x:100000,y:100000,width:3000000,height:1800000,rotation:0},table}];return d;
}
test('M7.9 C rich paragraphs split, join, insert empty paragraphs and replace ranges without dropping surviving run styles',()=>{
 const doc=richFixture(),bytes=writeSlidesPptx(doc),source=openSlidesPptx(bytes,doc.documentId,doc.title),shape=source.document.slides[0]!.shapes[0]!;if(shape.type!=='table')throw Error();
 const original=shape.table,t=structuredClone(original),initial=structuredClone(t.formats!['0:0']!.richText!);
 setSlideTableCellText(t,0,0,'A😀\nBC\n中文\nKeep');
 let p=t.formats!['0:0']!.richText!;
 assert.deepEqual(p[0]!.runs.map(r=>r.text),['A😀']);assert.equal(p[0]!.runs[0]!.style.bold,true);
 assert.deepEqual(p[1]!.runs.map(r=>r.text),['BC']);assert.equal(p[1]!.runs[0]!.style.italic,true);
 assert.equal(p[0]!.alignment,'center');assert.equal(p[1]!.alignment,'center');assert.deepEqual(p[1]!.endStyle,initial[0]!.endStyle);
 assert.deepEqual(p.slice(2),initial.slice(1));
 setSlideTableCellText(t,0,0,'A😀BC\n中文\nKeep');
 assert.deepEqual(t.formats!['0:0']!.richText,initial);
 setSlideTableCellText(t,0,0,'A😀BC中文\nKeep');p=t.formats!['0:0']!.richText!;
 assert.equal(p[0]!.alignment,'center');assert.equal(p[0]!.runs[2]!.style.underline,true);assert.deepEqual(p[0]!.endStyle,initial[1]!.endStyle);assert.deepEqual(p[1],initial[2]);
 setSlideTableCellText(t,0,0,'A😀BC中文\n\nKeep');p=t.formats!['0:0']!.richText!;
 assert.equal(p[1]!.runs.length,0);assert.deepEqual(p[2],initial[2]);
 const removed=structuredClone(original);setSlideTableCellText(removed,0,0,'中文\nKeep');assert.deepEqual(removed.formats!['0:0']!.richText?.[0],initial[1]);
 const empty=structuredClone(original);setSlideTableCellText(empty,0,0,'');assert.equal(empty.formats!['0:0']!.richText?.length,1);assert.equal(empty.formats!['0:0']!.richText?.[0]!.runs.length,0);
 const session=new DocumentSession(source.document,{saved:true});session.execute(replaceSlideTable(session.snapshot(),source.document.slides[0]!.id,shape.id,t));
 const edited=saveSlidesPptx(bytes,session.snapshot().document as SlidesDocument),back=openSlidesPptx(edited,doc.documentId,doc.title).document.slides[0]!.shapes[0]!;if(back.type!=='table')throw Error();
 assert.deepEqual(back.table.formats,t.formats);assert.deepEqual(back.table.cells,t.cells);session.undo();assert.deepEqual(session.snapshot().document,source.document);
});
test('M7.9 C compatible rich merges retain paragraphs, direct fonts, alignment and survive anchor relocation',()=>{
 const doc=richFixture(),shape=doc.slides[0]!.shapes[0]!;if(shape.type!=='table')throw Error();
 const t=shape.table,original=structuredClone(t),range={row:0,column:0,rowCount:1,columnCount:2};
 const merged=editSlideTableGrid(t,{kind:'merge',range});
 assert.deepEqual(t,original);assert.equal(merged.cells[0]![0],'A😀BC\n中文\nKeep\nOther');assert.equal(merged.cells[0]![1],'');
 const p=merged.formats!['0:0']!.richText!;
 assert.deepEqual(p.slice(0,3),t.formats!['0:0']!.richText);assert.deepEqual(p[3],slideTableCellParagraphs(t,0,1)[0]);
 assert.deepEqual(merged.formats!['0:0']!.fill,t.formats!['0:0']!.fill);assert.equal(merged.formats!['0:1'],undefined);
 const bad=structuredClone(t);bad.formats!['0:1']!.fill=rgb(20,30,40);assert.throws(()=>editSlideTableGrid(bad,{kind:'merge',range}),/conflicting cell geometry or paint/);
 const header=structuredClone(t);header.firstRow=true;assert.throws(()=>editSlideTableGrid(header,{kind:'merge',range:{row:0,column:0,rowCount:2,columnCount:1}}),/styled header boundary/);
 assert.throws(()=>setSlideTableCellText(merged,0,1,'Hidden'),/merged cell anchor/);
 const shifted=editSlideTableGrid(merged,{kind:'insert',axis:'column',index:1});
 const rescued=editSlideTableGrid(shifted,{kind:'delete',axis:'column',index:0});
 assert.deepEqual(rescued.formats!['0:0']!.richText,p);assert.equal(rescued.cells[0]![0],merged.cells[0]![0]);
 const split=editSlideTableGrid(rescued,{kind:'split',row:0,column:0});assert.deepEqual(split.formats!['0:0']!.richText,p);
 const bytes=writeSlidesPptx(doc),src=openSlidesPptx(bytes,doc.documentId,doc.title),session=new DocumentSession(src.document),s=src.document.slides[0]!;
 session.execute(replaceSlideTable(session.snapshot(),s.id,s.shapes[0]!.id,merged));const out=saveSlidesPptx(bytes,session.snapshot().document as SlidesDocument);
 const back=openSlidesPptx(out,doc.documentId,doc.title).document.slides[0]!.shapes[0]!;if(back.type!=='table')throw Error();assert.deepEqual(back.table.formats,merged.formats);assert.deepEqual(back.table.merges,merged.merges);
 for(const [name,part]of openOpc(bytes).parts)if(name!=='ppt/slides/slide1.xml')assert.deepEqual(openOpc(out).parts.get(name),part,name);
});
