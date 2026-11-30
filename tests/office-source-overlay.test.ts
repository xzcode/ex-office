// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,makeImageResource,type SheetsDocument,type WriterDocument,type SlidesDocument} from '@office-ex/core';
import {openOpc,writeZip,writeSheetsXlsx,writeWriterDocx,writeSlidesPptx,recoverEditableOffice,supportsSourceOverlay,saveSourceOverlay,parseXml,serializeXml,childElements} from '@office-ex/ooxml';
import {inspectForEditor,prepareCompatibleOfficeSave} from '@office-ex/format-service';
import {replaceParagraphRange} from '@office-ex/writer';
import {PNG} from './writer-image-fixture.js';
const S='http://schemas.openxmlformats.org/spreadsheetml/2006/main',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',X='http://schemas.microsoft.com/office/spreadsheetml/';
const enc=new TextEncoder(),dec=new TextDecoder();
function patch(bytes:Uint8Array,path:string,fn:(s:string)=>string){const pkg=openOpc(bytes),parts=new Map(pkg.parts),old=dec.decode(parts.get(path)!),next=fn(old);assert.notEqual(next,old);parts.set(path,enc.encode(next));return writeZip(parts);}
function assertParts(before:Uint8Array,after:Uint8Array,exceptions:string[]){const a=openOpc(before),b=openOpc(after);assert.equal(a.parts.size,b.parts.size);for(const [k,v]of a.parts)if(!exceptions.includes(k))assert.deepEqual(b.parts.get(k),v,k);}
function gridFixture(){
 const d=createDocument('sheets','overlay-grid','Synthetic');const s=d.sheets[0]!;
 for(const k of ['1:1','1:2','2:1'])s.cells[k]={value:{kind:'string',value:'Shared text'},style:{verticalAlignment:'center'}};
 s.cells['2:2']={value:{kind:'number',value:12},style:{verticalAlignment:'center'},numberFormat:'#,##0'};
 const pkg=openOpc(writeSheetsXlsx(d)),parts=new Map(pkg.parts);
 const wb=dec.decode(parts.get('xl/workbook.xml')!).replace('<workbook ','<workbook xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x15="'+X+'2010/11/main" xmlns:x15ac="'+X+'2010/11/ac" xmlns:xr="'+X+'2014/revision" xmlns:xcalcf="'+X+'2018/calcfeatures" mc:Ignorable="x15 xr xcalcf" ').replace('<sheets>','<mc:AlternateContent><mc:Choice Requires="x15"><x15ac:absPath url="/synthetic/"/></mc:Choice></mc:AlternateContent><xr:revisionPtr revIDLastSave="0" documentId="Synthetic"/><sheets>').replace('</workbook>','<extLst><ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}"><x15:workbookPr chartTrackingRefBase="1"/></ext><ext uri="{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"><xcalcf:calcFeatures><xcalcf:feature name="microsoft.com:LET_WF"/></xcalcf:calcFeatures></ext></extLst></workbook>');
 parts.set('xl/workbook.xml',enc.encode(wb));
 const ws=dec.decode(parts.get('xl/worksheets/sheet1.xml')!).replace(/t="inlineStr"([^>]*)><is><t xml:space="preserve">Shared text<\/t><\/is>/g,'t="s"$1><v>0</v>').replace('</worksheet>','<phoneticPr fontId="0" type="noConversion"/></worksheet>');
 assert.equal((ws.match(/t="s"/g)??[]).length,3);parts.set('xl/worksheets/sheet1.xml',enc.encode(ws));
 parts.set('xl/sharedStrings.xml',enc.encode('<sst xmlns="'+S+'" count="3" uniqueCount="1"><si><t>Shared text</t><phoneticPr fontId="0" type="noConversion"/></si></sst>'));
 parts.set('[Content_Types].xml',enc.encode(dec.decode(parts.get('[Content_Types].xml')!).replace('</Types>','<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')));
 parts.set('xl/_rels/workbook.xml.rels',enc.encode(dec.decode(parts.get('xl/_rels/workbook.xml.rels')!).replace('</Relationships>','<Relationship Id="rIdTestShared" Type="'+R+'/sharedStrings" Target="sharedStrings.xml"/></Relationships>')));
 return writeZip(parts);
}
test('M8 source overlay: workbook producer metadata, repeated shared values, scalar changes and new cells retain original styles and graph',async()=>{
 const bytes=gridFixture(),inspection=await inspectForEditor(bytes,'synthetic.xlsx','overlay-grid');assert.equal(inspection.sourceOverlay,true);assert.ok(inspection.editableCopy);
 const model=structuredClone(inspection.editableCopy.document) as SheetsDocument;
 assert.deepEqual(saveSourceOverlay(bytes,model.documentId,model),bytes);
 model.sheets[0]!.cells['1:1']!.value={kind:'string',value:'Independent update'};
 model.sheets[0]!.cells['2:2']!.value={kind:'number',value:45};
 model.sheets[0]!.cells['3:3']={value:{kind:'boolean',value:true}};
 const envelope=enc.encode(JSON.stringify({mode:'source-overlay',documentId:model.documentId,document:model})),out=prepareCompatibleOfficeSave('xlsx',envelope,model.documentId,bytes);
 const next=recoverEditableOffice(out,model.documentId,model.title).document as SheetsDocument;
 assert.deepEqual(next,model);assert.equal(next.sheets[0]!.cells['1:2']!.value.kind,'string');assert.deepEqual(next.sheets[0]!.cells['1:2']!.value,{kind:'string',value:'Shared text'});
 assertParts(bytes,out,['xl/worksheets/sheet1.xml','xl/sharedStrings.xml']);
 const x=openOpc(out),shared=dec.decode(x.parts.get('xl/sharedStrings.xml')!);assert.match(shared,/count="2"/);assert.match(shared,/Shared text/);
 const ws=dec.decode(x.parts.get('xl/worksheets/sheet1.xml')!);assert.match(ws,/Independent update/);assert.match(ws,/phoneticPr/);
 const changed=structuredClone(next);changed.sheets[0]!.cells['1:1']!.style!.bold=true;assert.throws(()=>saveSourceOverlay(bytes,model.documentId,changed),/formatting changed/i);
 const second=structuredClone(model);second.sheets[0]!.cells['1:2']!.value={kind:'boolean',value:false};const again=saveSourceOverlay(bytes,model.documentId,second);assert.deepEqual(recoverEditableOffice(again,model.documentId,model.title).document,second);
 const dependent=patch(bytes,'xl/worksheets/sheet1.xml',s=>s.replace('<v>12</v>','<f>6*2</f><v>12</v>'));
 assert.equal(supportsSourceOverlay(dependent,model),false);
 assert.throws(()=>saveSourceOverlay(dependent,model.documentId,model),/dependent|formula/i);
 const unknown=patch(bytes,'xl/workbook.xml',s=>s.replace('</xcalcf:calcFeatures>','<xcalcf:unexpected/></xcalcf:calcFeatures>'));
 assert.equal(supportsSourceOverlay(unknown,model),false);
});
test('M8 source overlay: Word original paragraph text, direct style and unknown source decoration remain intact',async()=>{
 const d=createDocument('writer','overlay-word','Synthetic');d.sections[0]!.blocks=[{id:'p',type:'paragraph',runs:[{id:'r',type:'text',text:'Before',style:{bold:true}}]},{id:'p2',type:'paragraph',runs:[{id:'r2',type:'text',text:'Other'}]}];
 const bytes=patch(writeWriterDocx(d),'word/document.xml',s=>s.replace('Before</w:t>','Before</w:t>').replace('<w:rPr>','<w:rPr><w:smallCaps/>'));
 const v=await inspectForEditor(bytes,'word.docx',d.documentId);assert.equal(v.sourceOverlay,true,v.semanticFailure?.detail);const base=v.editableCopy!.document as WriterDocument;
 const s=new DocumentSession(base,{saved:true}),p=base.sections[0]!.blocks[0]!;
 s.execute(replaceParagraphRange(s.snapshot(),p.id,0,6,'After','overlay'));
 const model=s.snapshot().document,out=saveSourceOverlay(bytes,d.documentId,model);
 assertParts(bytes,out,['word/document.xml']);
 assert.match(dec.decode(openOpc(out).parts.get('word/document.xml')!),/smallCaps/);assert.match(dec.decode(openOpc(out).parts.get('word/document.xml')!),/After/);
});
test('M8 source overlay: PPTX direct text editing retains source extension and raster; unsupported geometry changes require copy',async()=>{
 const d=createDocument('slides','overlay-ppt','Synthetic'),img=makeImageResource(PNG);d.resources[img.id]=img;
 const g={x:100000,y:100000,width:3000000,height:1000000,rotation:0};
 d.slides[0]!.shapes=[{id:'text',type:'text',geometry:g,runs:[{id:'r',type:'text',text:'Before',style:{bold:true}}]},{id:'pic',type:'image',geometry:{...g,y:1500000},resourceId:img.id}];
 const bytes=patch(writeSlidesPptx(d),'ppt/slides/slide1.xml',s=>s.replace('</p:sld>','<p:extLst><p:ext uri="{11111111-1111-1111-1111-111111111111}"/></p:extLst></p:sld>'));
 const v=await inspectForEditor(bytes,'deck.pptx',d.documentId);assert.equal(v.sourceOverlay,true,v.semanticFailure?.detail);const model=structuredClone(v.editableCopy!.document) as SlidesDocument;
 const shape=model.slides[0]!.shapes[0]!;if(shape.type!=='text')throw Error();shape.runs[0]!.text='After';
 const out=saveSourceOverlay(bytes,d.documentId,model);assertParts(bytes,out,['ppt/slides/slide1.xml']);assert.match(dec.decode(openOpc(out).parts.get('ppt/slides/slide1.xml')!),/extLst/);
 const changed=structuredClone(model);changed.slides[0]!.shapes[0]!.geometry.x+=100;assert.throws(()=>saveSourceOverlay(bytes,d.documentId,changed),/geometry changed/);
});
