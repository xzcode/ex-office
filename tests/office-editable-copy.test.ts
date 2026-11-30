// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,makeImageResource,DEFAULT_SLIDE_TABLE_STYLE,type SheetsDocument,type WriterDocument,type SlidesDocument} from '@office-ex/core';
import {openOpc,writeZip,openSheetsXlsx,writeSheetsXlsx,openWriterDocx,writeWriterDocx,openSlidesPptx,writeSlidesPptx,recoverEditableOffice} from '@office-ex/ooxml';
import {inspectForEditor,prepareSheetsSave,prepareWriterDocxSave,prepareSlidesSave,serializeDraft} from '@office-ex/format-service';
import {setCells} from '@office-ex/sheets';
import {replaceParagraphRange} from '@office-ex/writer';
import {parseDocxSave,parseCompatibilitySave} from '../apps/desktop/src/ipc-policy.js';
import {PNG} from './writer-image-fixture.js';
const enc=new TextEncoder(),dec=new TextDecoder();
const rgb=(red:number,green:number,blue:number)=>({kind:'rgba' as const,red,green,blue,alpha:255});
function change(bytes:Uint8Array,path:string,fn:(s:string)=>string){const pkg=openOpc(bytes),parts=new Map(pkg.parts),s=dec.decode(parts.get(path)!);const next=fn(s);assert.notEqual(next,s);parts.set(path,enc.encode(next));return writeZip(parts);}
function extended(bytes:Uint8Array,path:string,root:string,tail:string){return change(bytes,path,s=>s.replace('<'+root+' ','<'+root+' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:modern="urn:synthetic:future-office" mc:Ignorable="modern" ').replace('</'+root+'>',tail+'</'+root+'>'));}
test('M8 recovery: ordinary future-producer XLSX opens normal editable copy with all sheet/cell types, formatting and supported formula; unknown formula cache becomes value',async()=>{
 const d=createDocument('sheets','recovered-xlsx','Synthetic');const s=d.sheets[0]!;
 s.cells['1:1']={value:{kind:'string',value:'普通文本'},style:{bold:true,verticalAlignment:'center',fill:rgb(240,220,180)}};s.cells['1:2']={value:{kind:'number',value:12},numberFormat:'#,##0'};
 s.cells['2:1']={value:{kind:'boolean',value:true}};s.cells['2:2']={value:{kind:'formula',source:'=B1*2'}};s.cells['3:2']={value:{kind:'formula',source:'=B1*3'}};
 s.rows['1']={height:203200};s.columns['1']={width:2000000};s.merges=[{row:4,column:1,rowCount:1,columnCount:2}];
 const second=structuredClone(createDocument('sheets','other').sheets[0]!);second.id='sheet-2';second.name='第二张';second.cells['1:1']={value:{kind:'string',value:'保留数据'}};d.sheets.push(second);
 let bytes=writeSheetsXlsx(d);bytes=extended(bytes,'xl/workbook.xml','workbook','<extLst><ext uri="{123}"><modern:producer/></ext></extLst>');
 bytes=change(bytes,'xl/styles.xml',s=>s.replace('name="Normal"','name="常规"'));
 bytes=change(bytes,'xl/worksheets/sheet1.xml',s=>s.replace('<f>B1*3</f>','<f>UNSUPPORTED(B1)</f>'));
 const before=Uint8Array.from(bytes),inspection=await inspectForEditor(bytes,'modern.xlsx',d.documentId);
 assert.equal(inspection.report.readOnly,true);assert.ok(inspection.editableCopy);assert.equal(inspection.editableCopy.format,'xlsx');
 const model=inspection.editableCopy.document;if(model.kind!=='sheets')throw Error();
 assert.equal(model.sheets.length,2);assert.deepEqual(model.sheets[0]!.cells['1:1']!.value,s.cells['1:1']!.value);assert.equal(model.sheets[0]!.cells['1:1']!.style?.verticalAlignment,'center');assert.deepEqual(model.sheets[0]!.cells['1:1']!.style?.fill,rgb(240,220,180));
 assert.deepEqual(model.sheets[0]!.cells['1:2']!.value,{kind:'number',value:12});assert.equal(model.sheets[0]!.cells['1:2']!.numberFormat,'#,##0');
 assert.deepEqual(model.sheets[0]!.cells['2:1']!.value,{kind:'boolean',value:true});
 assert.deepEqual(model.sheets[0]!.cells['2:2']!.value,{kind:'formula',source:'=B1*2'});assert.deepEqual(model.sheets[0]!.cells['3:2']!.value,{kind:'number',value:36});assert.equal(inspection.editableCopy.losses.formulas,1);
 assert.deepEqual(model.sheets[0]!.merges,s.merges);assert.equal(model.sheets[1]!.cells['1:1']!.value.kind,'string');
 const session=new DocumentSession(model,{saved:true});session.execute(setCells(session.snapshot(),model.sheets[0]!.id,[{row:1,column:2,cell:{value:{kind:'number',value:21},numberFormat:'#,##0'}}]));
 const output=prepareSheetsSave('xlsx',serializeDraft(session.snapshot().document),d.documentId);
 assert.equal((await inspectForEditor(output,'copy.xlsx',d.documentId)).report.readOnly,false);
 assert.equal(openSheetsXlsx(output,d.documentId).document.sheets[0]!.cells['1:2']!.value.kind,'number');assert.deepEqual(bytes,before);
});
test('M8 recovery: Word retains hyperlinks as editable text, table cells, inline raster and direct font properties',async()=>{
 const d=createDocument('writer','recovered-word','Synthetic'),image=makeImageResource(PNG);d.resources[image.id]=image;
 d.sections[0]!.blocks=[{id:'p',type:'paragraph',runs:[{id:'r',type:'text',text:'Editable linked text',style:{bold:true,fontSize:152400,color:rgb(30,60,90)}}]},
 {id:'tbl',type:'table',columnWidths:[1800*635,1800*635],rows:[{id:'row',cells:[{id:'c1',blocks:[{id:'p1',type:'paragraph',runs:[{id:'r1',type:'text',text:'表格甲'}]}]},{id:'c2',blocks:[{id:'p2',type:'paragraph',runs:[{id:'r2',type:'text',text:'表格乙'}]}]}]}],cellPadding:{top:38100,bottom:38100,left:38100,right:38100}},
 {id:'pic',type:'paragraph',runs:[{id:'img',type:'image',resourceId:image.id,width:762000,height:381000}]}];
 const native=writeWriterDocx(d);
 const bytes=change(native,'word/document.xml',s=>s.replace(/<w:r>([\s\S]*?Editable linked text[\s\S]*?)<\/w:r>/,'<w:hyperlink w:anchor="Target"><w:r>$1</w:r></w:hyperlink>'));
 const original=Uint8Array.from(bytes),inspection=await inspectForEditor(bytes,'document.docx',d.documentId);assert.equal(inspection.report.readOnly,true);assert.ok(inspection.editableCopy);
 const model=inspection.editableCopy.document;if(model.kind!=='writer')throw Error();const blocks=model.sections[0]!.blocks,p=blocks[0]!;if(p.type!=='paragraph')throw Error();
 assert.equal(p.runs[0]!.type,'text');if(p.runs[0]!.type==='text'){assert.equal(p.runs[0]!.text,'Editable linked text');assert.equal(p.runs[0]!.style?.bold,true);}
 const t=blocks[1]!;if(t.type!=='table')throw Error();assert.equal(t.rows[0]!.cells.length,2);
 assert.ok(Object.values(model.resources).some(r=>r.sha256===image.sha256));const s=new DocumentSession(model,{saved:true});s.execute(replaceParagraphRange(s.snapshot(),p.id,0,8,'Updated','recover-text'));
 const output=prepareWriterDocxSave(serializeDraft(s.snapshot().document),d.documentId);assert.equal((await inspectForEditor(output,'copy.docx',d.documentId)).report.readOnly,false);assert.deepEqual(bytes,original);
});
test('M8 recovery: PPT keeps native slide size, shape coordinates, text, table and raster instead of text-only preview',async()=>{
 const d=createDocument('slides','recovered-ppt','Synthetic'),img=makeImageResource(PNG);d.resources[img.id]=img;
 const g={x:123000,y:321000,width:3000000,height:1200000,rotation:0};
 d.slides[0]!.shapes=[{id:'t',type:'text',geometry:g,runs:[{id:'r',type:'text',text:'Title',style:{bold:true,fontSize:254000}},{id:'r2',type:'text',text:'\nSecond'}]},
 {id:'pic',type:'image',geometry:{x:6000000,y:1000000,width:1000000,height:800000,rotation:0},resourceId:img.id},
 {id:'tbl',type:'table',geometry:{x:100000,y:2500000,width:2000000,height:1000000,rotation:0},table:{columnWidths:[1000000,1000000],rowHeights:[1000000],cells:[['左','右']],styleId:DEFAULT_SLIDE_TABLE_STYLE}}];
 const bytes=extended(writeSlidesPptx(d),'ppt/slides/slide1.xml','p:sld','<p:extLst><p:ext uri="{123}"><modern:producer/></p:ext></p:extLst>'),before=Uint8Array.from(bytes);
 const result=await inspectForEditor(bytes,'deck.pptx',d.documentId);assert.equal(result.report.readOnly,true);assert.ok(result.editableCopy);
 const model=result.editableCopy.document;if(model.kind!=='slides')throw Error();assert.deepEqual(model.size,d.size);assert.equal(model.slides[0]!.shapes.length,3);
 const shape=model.slides[0]!.shapes[0]!;if(shape.type!=='text')throw Error();assert.deepEqual(shape.geometry,g);assert.equal(shape.runs.map(r=>r.text).join(''),'Title\nSecond');
 const table=model.slides[0]!.shapes[2]!;if(table.type!=='table')throw Error();assert.deepEqual(table.table.cells,[['左','右']]);assert.ok(Object.values(model.resources).some(r=>r.sha256===img.sha256));
 const edited=structuredClone(model);const es=edited.slides[0]!.shapes[0]!;if(es.type!=='text')throw Error();es.runs[0]!.text='Edited';const output=prepareSlidesSave('pptx',serializeDraft(edited),d.documentId);
 assert.equal((await inspectForEditor(output,'copy.pptx',d.documentId)).report.readOnly,false);assert.deepEqual(bytes,before);
});
test('M8 copy boundary: explicit protections are not bypassed; declaration-only MC is not a reason for original rejection',async()=>{
 const d=createDocument('sheets','protected-copy');d.sheets[0]!.cells['1:1']={value:{kind:'string',value:'Data'}};
 const base=writeSheetsXlsx(d),harmless=change(base,'xl/workbook.xml',s=>s.replace('<workbook ','<workbook xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:future="urn:synthetic:future" xmlns:newer="urn:synthetic:newer" mc:Ignorable="future newer" '));
 assert.equal((await inspectForEditor(harmless,'ordinary.xlsx',d.documentId)).report.readOnly,false);
 const protectedBytes=change(base,'xl/workbook.xml',s=>s.replace('<sheets>','<workbookProtection lockStructure="1"/><sheets>'));
 assert.throws(()=>recoverEditableOffice(protectedBytes,d.documentId,d.title),/protection/i);assert.equal((await inspectForEditor(protectedBytes,'protected.xlsx',d.documentId)).editableCopy,undefined);
 const sheetProtected=change(base,'xl/worksheets/sheet1.xml',s=>s.replace('</worksheet>','<sheetProtection sheet="1"/></worksheet>'));
 assert.throws(()=>recoverEditableOffice(sheetProtected,d.documentId,d.title),/protection/i);
 const w=createDocument('writer','protected-word');const wp=change(writeWriterDocx(w),'word/document.xml',s=>s.replace('<w:body>','<w:body><w:permStart w:id="1" w:edGrp="everyone"/>'));
 assert.throws(()=>recoverEditableOffice(wp,w.documentId,w.title),/protection/i);
 const p=createDocument('slides','protected-slides');const pp=change(writeSlidesPptx(p),'ppt/presentation.xml',s=>s.replace('</p:presentation>','<p:modifyVerifier/></p:presentation>'));
 assert.throws(()=>recoverEditableOffice(pp,p.documentId,p.title),/protection/i);
 const req={documentId:'tab-1',sourceToken:'source-1',bytes:new Uint8Array([1,2]),revision:2,contentId:'tab-1:content:2',saveAs:true,title:'Copy',recoveryCopy:true as const};assert.deepEqual(parseDocxSave(req),req);
 for(const invalid of [{...req,saveAs:false},{...req,sourceToken:undefined},{...req,recoveryCopy:false}])assert.throws(()=>parseDocxSave(invalid),/copy/i);
 assert.throws(()=>parseCompatibilitySave({...req,format:'xlsx'}));
});
