// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,DEFAULT_SLIDE_TABLE_STYLE,validateDocument,type SlideTableData,type SlidesDocument,type SheetsDocument} from '@office-ex/core';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,writeSlidesPptx,openSlidesPptx,saveSlidesPptx,openOpc,writeZip} from '@office-ex/ooxml';
import {formatCells,setCells} from '@office-ex/sheets';
import {editSlideTableGrid,setSlideTableCellText,editSlideTable,replaceSlideTable} from '@office-ex/slides';
import {inspectForEditor,prepareSheetsSave,prepareSlidesSave,serializeDraft,writeLegacyXls,openLegacyXls,writeLegacyPpt} from '@office-ex/format-service';
import {buildSlideScene} from '@office-ex/render';
const rgb=(red:number,green:number,blue:number)=>({kind:'rgba' as const,red,green,blue,alpha:255});
const color=rgb(34,68,102);
const sameParts=(before:Uint8Array,after:Uint8Array,except:string[])=>{
 const a=openOpc(before),b=openOpc(after);for(const [name,bytes] of a.parts)if(!except.includes(name))assert.deepEqual(b.parts.get(name),bytes,name);
};
test('M7.8 native XLSX diagonal directions, mixed outlines, source styles, formatting, and formula caches survive roundtrip',async()=>{
 const d=createDocument('sheets','diagonal'),sheet=d.sheets[0]!;
 sheet.cells['1:1']={value:{kind:'number',value:12},style:{diagonalBorder:{line:'mediumDashDot',color,up:true,down:true},borderEdges:{bottom:{line:'double',color:rgb(2,4,6)}}}};
 sheet.cells['2:1']={value:{kind:'formula',source:'=A1*2'},style:{diagonalBorder:{line:'thin',color,down:true}}};
 sheet.cells['1:2']={value:{kind:'string',value:'Header'},style:{border:{color,width:9525},diagonalBorder:{line:'dotted',color,up:true}}};
 const bytes=writeSheetsXlsx(d),src=openSheetsXlsx(bytes,d.documentId,d.title);
 assert.equal((await inspectForEditor(bytes,'diagonal.xlsx',d.documentId)).report.readOnly,false);
 for(const key of ['1:1','2:1','1:2'])assert.deepEqual(src.document.sheets[0]!.cells[key]!.style,sheet.cells[key]!.style);
 assert.deepEqual(saveSheetsXlsx(bytes,src.document),bytes);
 const model=structuredClone(src.document);model.sheets[0]!.cells['1:1']!.value={kind:'number',value:21};
 const changed=prepareSheetsSave('xlsx',serializeDraft(model),d.documentId,bytes);
 sameParts(bytes,changed,['xl/worksheets/sheet1.xml']);
 const back=openSheetsXlsx(changed,d.documentId,d.title);
 assert.ok(back.cachedValues.some(([k,v])=>k==='sheet-1!2:1'&&v.kind==='number'&&v.value===42));
 const session=new DocumentSession(back.document,{saved:true});
 session.execute(formatCells(session.snapshot(),sheet.id,{row:1,column:1,rowCount:1,columnCount:1},{style:{bold:true,border:{width:25400,color:rgb(20,40,60)}}}));
 const edited=session.snapshot().document as SheetsDocument;
 assert.deepEqual(edited.sheets[0]!.cells['1:1']!.style?.diagonalBorder,sheet.cells['1:1']!.style?.diagonalBorder);
 const out=saveSheetsXlsx(changed,edited),after=openSheetsXlsx(out,d.documentId,d.title);
 assert.equal(after.document.sheets[0]!.cells['1:1']!.style?.bold,true);
 assert.deepEqual(after.document.sheets[0]!.cells['1:1']!.style?.diagonalBorder,sheet.cells['1:1']!.style?.diagonalBorder);
 session.undo();assert.deepEqual(session.snapshot().document,back.document);
 const legacy=openLegacyXls(writeLegacyXls(d),d.documentId,d.title);assert.deepEqual(legacy.document.sheets[0]!.cells['1:1']!.style?.diagonalBorder,sheet.cells['1:1']!.style?.diagonalBorder);
 const bad=structuredClone(d);bad.sheets[0]!.cells['1:1']!.style!.diagonalBorder={line:'thin',color};assert.throws(()=>validateDocument(bad),/diagonal border direction/i);
 const pkg=openOpc(bytes),parts=new Map(pkg.parts);const xml=new TextDecoder().decode(parts.get('xl/styles.xml')!);
 const broken=xml.replace('diagonalUp="1" diagonalDown="1"','outline="0" diagonalUp="1" diagonalDown="1"');assert.notEqual(broken,xml);
 parts.set('xl/styles.xml',new TextEncoder().encode(broken));assert.throws(()=>openSheetsXlsx(writeZip(parts),d.documentId,d.title),/nonoutline/);
});
function richTable():SlidesDocument{
 const d=createDocument('slides','rich-table'),table:SlideTableData={columnWidths:[1500000,1500000],rowHeights:[1000000,1000000],cells:[['Bold Tail\n第二行','Other'],['','']],styleId:DEFAULT_SLIDE_TABLE_STYLE,formats:{'0:0':{fill:rgb(240,240,240),richText:[
 {alignment:'center',runs:[{text:'Bold',style:{bold:true,fontFamily:'Arial',fontSize:254000,color}},{text:' Tail',style:{italic:true,fontFamily:'Calibri',fontSize:190500,color:rgb(140,20,40)}}],endStyle:{fontSize:228600}},
 {alignment:'end',runs:[{text:'第二行',style:{underline:true,fontSize:228600}}],endStyle:{fontSize:190500}}
 ]}}};
 d.slides[0]!.shapes=[{id:'table',type:'table',geometry:{x:100000,y:200000,width:3000000,height:2000000,rotation:0},table}];
 return d;
}
test('M7.9 rich native PPTX tables preserve direct run fonts, paragraph ends, editing, formatting, and structural shifts',async()=>{
 const d=richTable(),bytes=writeSlidesPptx(d),src=openSlidesPptx(bytes,d.documentId,d.title),shape=src.document.slides[0]!.shapes[0]!;
 assert.equal((await inspectForEditor(bytes,'table.pptx',d.documentId)).report.readOnly,false);assert.equal(shape.type,'table');if(shape.type!=='table')throw Error();
 const prior=d.slides[0]!.shapes[0]!;if(prior.type!=='table')throw Error();
 assert.deepEqual(shape.table.formats?.['0:0']?.richText,prior.table.formats?.['0:0']?.richText);
 assert.deepEqual(saveSlidesPptx(bytes,src.document),bytes);
 const table=structuredClone(shape.table);
 setSlideTableCellText(table,0,0,'Bold New Tail\n第二行');
 assert.deepEqual(table.formats?.['0:0']?.richText?.[0]?.runs.map(r=>r.text),['Bold',' New Tail']);
 assert.equal(table.formats?.['0:0']?.richText?.[0]?.runs[0]?.style.bold,true);
 assert.equal(table.formats?.['0:0']?.richText?.[0]?.runs[1]?.style.italic,true);
 const joined=structuredClone(table);setSlideTableCellText(joined,0,0,'Bold New Tail第二行');assert.equal(joined.formats?.['0:0']?.richText?.length,1);assert.equal(joined.formats?.['0:0']?.richText?.[0]?.runs.at(-1)?.style.underline,true);
 const merged=editSlideTableGrid(table,{kind:'merge',range:{row:0,column:0,rowCount:1,columnCount:2}});assert.equal(merged.cells[0]![0],'Bold New Tail\n第二行\nOther');assert.equal(merged.formats?.['0:0']?.richText?.length,3);
 let shifted=editSlideTableGrid(table,{kind:'format',range:{row:0,column:0,rowCount:1,columnCount:1},format:{textStyle:{underline:true}}});
 assert.ok(shifted.formats?.['0:0']?.richText?.every(p=>p.runs.every(r=>r.style.underline)));
 shifted=editSlideTableGrid(shifted,{kind:'insert',axis:'row',index:0});
 assert.equal(shifted.cells[1]![0],'Bold New Tail\n第二行');
 assert.ok(shifted.formats?.['1:0']?.richText);
 const s=new DocumentSession(src.document,{saved:true});s.execute(replaceSlideTable(s.snapshot(),src.document.slides[0]!.id,shape.id,shifted));
 const output=prepareSlidesSave('pptx',serializeDraft(s.snapshot().document),d.documentId,bytes);
 const reopened=openSlidesPptx(output,d.documentId,d.title).document.slides[0]!.shapes[0]!;if(reopened.type!=='table')throw Error();
 assert.deepEqual(reopened.table.formats?.['1:0']?.richText,shifted.formats?.['1:0']?.richText);
 sameParts(bytes,output,['ppt/slides/slide1.xml','[Content_Types].xml']);
 const projected=buildSlideScene(s.snapshot(),src.document.slides[0]!.id).shapes[0]!;if(projected.type!=='table')throw Error();
 assert.deepEqual(projected.table.formats?.['1:0']?.richText?.[0]?.runs[0]?.style.color,color);
 s.undo();assert.deepEqual(s.snapshot().document,src.document);s.redo();
 const reset=editSlideTableGrid(shifted,{kind:'resetFormat',range:{row:1,column:0,rowCount:1,columnCount:1}});
 setSlideTableCellText(reset,1,0,'Plain');assert.equal(reset.formats?.['1:0'],undefined);
 const bad=richTable();const t=bad.slides[0]!.shapes[0]!;if(t.type!=='table')throw Error();t.table.cells[0]![0]='Invalid';assert.throws(()=>validateDocument(bad),/do not match cell text/i);
 assert.throws(()=>writeLegacyPpt(d));
});
