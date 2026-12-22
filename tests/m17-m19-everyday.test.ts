// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,cloneData,type SheetsDocument,type SlidesDocument} from '@office-ex/core';
import {duplicateSheet,fillNumericSeries,pasteCellsSpecial,setCells,createDataTable,setNativeAutoFilter,WorkbookCalculator,parseFormula} from '@office-ex/sheets';
import {addSlide,setSlideHidden,slideshowOrder,setSlideSizePreset,SLIDE_SIZE_PRESETS} from '@office-ex/slides';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,writeSlidesPptx,openSlidesPptx,saveSlidesPptx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls,writeLegacyPpt} from '@office-ex/format-service';
const r=(row:number,column:number,rowCount:number,columnCount:number)=>({row,column,rowCount,columnCount});
const book=(s:DocumentSession)=>s.snapshot().document as SheetsDocument;
const deck=(s:DocumentSession)=>s.snapshot().document as SlidesDocument;
function sheetFixture(){
 const d=createDocument('sheets','m17-basics');d.defaultTextStyle.fontFamily='Arial';
 d.sheets[0]!.cells={
  '1:1':{value:{kind:'number',value:7},numberFormat:'0.00',style:{bold:true}},
  '1:2':{value:{kind:'formula',source:'=A1*2'},style:{italic:true}},
  '1:3':{value:{kind:'formula',source:'=Sheet1!A1+Other!A1'}},
  '2:1':{value:{kind:'string',value:'001'}},
  '2:2':{value:{kind:'boolean',value:true}},
  '3:1':{value:{kind:'number',value:100},style:{underline:true},numberFormat:'0.0'},
  '3:2':{value:{kind:'formula',source:'=A1+1'},style:{bold:true}},
 };
 d.sheets.push({id:'sheet-2',name:'Other',cells:{'1:1':{value:{kind:'number',value:2}},'1:2':{value:{kind:'formula',source:'=Sheet1!A1'}}},rows:{},columns:{},merges:[]});
 return new DocumentSession(d,{saved:true});
}
test('M17 duplicate sheet preserves cells, local refs and cross-sheet refs, retargets explicit self refs, and reopens XLS/XLSX',()=>{
 const s=sheetFixture(),before=s.snapshot();
 s.execute(duplicateSheet(before,'sheet-1','Copy 1','copy1'));
 const d=book(s);assert.deepEqual(d.sheets.map(s=>s.name),['Sheet1','Copy 1','Other']);
 const copy=d.sheets[1]!,v=copy.cells['1:3']!.value;assert.equal(v.kind,'formula');assert.deepEqual(parseFormula(v.source),parseFormula("='Copy 1'!A1+Other!A1"));
 assert.deepEqual(copy.cells['1:2'],d.sheets[0]!.cells['1:2']);
 assert.deepEqual(d.sheets[2],before.document.kind==='sheets'?before.document.sheets[1]:undefined);
 s.execute(setCells(s.snapshot(),'copy1',[{row:1,column:1,cell:{value:{kind:'number',value:20}}}]));
 const calc=new WorkbookCalculator().calculate(book(s));assert.deepEqual(calc.get('copy1',1,2).value,{kind:'number',value:40});assert.deepEqual(calc.get('copy1',1,3).value,{kind:'number',value:22});assert.deepEqual(calc.get('sheet-1',1,3).value,{kind:'number',value:9});
 for(const reopened of [openSheetsXlsx(writeSheetsXlsx(book(s)),'m17-basics','Copy').document,openLegacyXls(writeLegacyXls(book(s)),'m17-basics','Copy').document]){
  assert.deepEqual(reopened.sheets.map(s=>s.name),['Sheet1','Copy 1','Other']);
  const computed=new WorkbookCalculator().calculate(reopened);
  assert.deepEqual(computed.get(reopened.sheets[1]!.id,1,3).value,{kind:'number',value:22});
 }
 s.undo();s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M17 duplicate native table allocates new workbook identities and retains filter references',()=>{
 const s=sheetFixture();
 s.execute(setCells(s.snapshot(),'sheet-1',[{row:8,column:1,cell:{value:{kind:'string',value:'Name'}}},{row:8,column:2,cell:{value:{kind:'string',value:'Amount'}}},{row:9,column:1,cell:{value:{kind:'string',value:'A'}}},{row:9,column:2,cell:{value:{kind:'number',value:3}}}]));
 s.execute(createDataTable(s.snapshot(),'sheet-1',r(8,1,2,2)));
 s.execute(setNativeAutoFilter(s.snapshot(),'sheet-1',r(8,1,2,2),[{column:2,operator:'greater',value:'1'}]));
 const bytes=writeSheetsXlsx(book(s)),source=openSheetsXlsx(bytes,'m17-table','Table'),q=new DocumentSession(source.document);
 const id=book(q).sheets[0]!.id;q.execute(duplicateSheet(q.snapshot(),id,'Table copy','table-copy'));
 const a=book(q).sheets[0]!,b=book(q).sheets[1]!;
 assert.notEqual(a.tables![0]!.id,b.tables![0]!.id);assert.notEqual(a.tables![0]!.name,b.tables![0]!.name);
 assert.equal(b.autoFilter?.tableId,b.tables![0]!.id);
 const reopened=openSheetsXlsx(saveSheetsXlsx(bytes,book(q)),'m17-table','Table').document;
 assert.equal(reopened.sheets[1]!.tables?.length,1);assert.equal(reopened.sheets[1]!.autoFilter?.tableId,reopened.sheets[1]!.tables![0]!.id);
});
test('M17 paste values preserves types and target cell formats, rejects stale formula results; formats preserve values',()=>{
 const s=sheetFixture(),before=s.snapshot(),range=r(1,1,2,2),calc=new WorkbookCalculator().calculate(book(s));
 assert.throws(()=>pasteCellsSpecial(before,'sheet-1',range,'sheet-1',3,1,'values',{revision:before.revision+1,get:calc.get}));
 s.execute(pasteCellsSpecial(before,'sheet-1',range,'sheet-1',3,1,'values',{revision:before.revision,get:calc.get}));
 const cells=book(s).sheets[0]!.cells;assert.deepEqual(cells['3:1']!.value,{kind:'number',value:7});assert.equal(cells['3:1']!.style?.underline,true);assert.equal(cells['3:1']!.numberFormat,'0.0');assert.deepEqual(cells['3:2']!.value,{kind:'number',value:14});assert.deepEqual(cells['4:1']!.value,{kind:'string',value:'001'});assert.deepEqual(cells['4:2']!.value,{kind:'boolean',value:true});
 s.undo();s.execute(pasteCellsSpecial(s.snapshot(),'sheet-1',range,'sheet-1',3,1,'formats'));
 const out=book(s).sheets[0]!.cells;assert.deepEqual(out['3:1']!.value,{kind:'number',value:100});assert.equal(out['3:1']!.style?.bold,true);assert.equal(out['3:1']!.style?.underline,undefined);assert.equal(out['3:1']!.numberFormat,'0.00');assert.deepEqual(out['3:2']!.value,{kind:'formula',source:'=A1+1'});assert.equal(out['3:2']!.style?.italic,true);
 const opened=openSheetsXlsx(writeSheetsXlsx(book(s)),'m17-paste','Paste').document;assert.equal(opened.sheets[0]!.cells['3:1']!.style?.bold,true);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M17 numeric series retains formatting, supports negative/fractional increments and atomic undo',()=>{
 const s=sheetFixture(),before=s.snapshot();
 s.execute(fillNumericSeries(before,'sheet-1',r(1,1,4,1),-2.5));
 assert.deepEqual([1,2,3,4].map(i=>book(s).sheets[0]!.cells[i+':1']!.value),[7,4.5,2,-.5].map(value=>({kind:'number',value})));
 assert.equal(book(s).sheets[0]!.cells['3:1']!.numberFormat,'0.0');assert.equal(s.historyUsage.items,1);
 assert.throws(()=>fillNumericSeries(s.snapshot(),'sheet-1',r(1,1,2,2),1));assert.throws(()=>fillNumericSeries(s.snapshot(),'sheet-1',r(1,1,4,1),0));
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
function slidesFixture(){
 const d=createDocument('slides','m18-basics');
 d.slides[0]!.shapes=[{id:'box1',type:'text',geometry:{x:12700,y:25400,width:1270000,height:635000,rotation:0},runs:[{id:'run1',type:'text',text:'Keep me'}],textStyle:{fontFamily:'Arial'}}];
 const s=new DocumentSession(d,{saved:true});s.execute(addSlide(s.snapshot(),1,'slide-2'));s.execute(addSlide(s.snapshot(),2,'slide-3'));return s;
}
test('M18 hidden slides roundtrip native show flag, keep editor order, skip during presentation, and can be unhidden',()=>{
 const s=slidesFixture(),before=s.snapshot(),bytes=writeSlidesPptx(deck(s)),source=openSlidesPptx(bytes,'m18-basics','Slides'),q=new DocumentSession(source.document,{saved:true});
 q.execute(setSlideHidden(q.snapshot(),'slide-2',true));assert.deepEqual(slideshowOrder(q.snapshot()),{ids:['slide-1','slide-3'],start:0});assert.deepEqual(slideshowOrder(q.snapshot(),'slide-2'),{ids:['slide-1','slide-3'],start:1});
 const output=saveSlidesPptx(bytes,deck(q)),a=openOpc(bytes),b=openOpc(output);
 assert.match(new TextDecoder().decode(b.parts.get('ppt/slides/slide2.xml')!),/show="0"/);
 for(const [path,data]of a.parts)if(path!=='ppt/slides/slide2.xml')assert.deepEqual(b.parts.get(path),data,path);
 const reopened=openSlidesPptx(output,'m18-basics','Slides').document;assert.equal(reopened.slides.length,3);assert.equal(reopened.slides[1]!.hidden,true);
 assert.throws(()=>writeLegacyPpt(deck(q)));
 const t=new DocumentSession(reopened);t.execute(setSlideHidden(t.snapshot(),'slide-2',false));assert.deepEqual(slideshowOrder(t.snapshot()),{ids:['slide-1','slide-2','slide-3'],start:0});assert.equal(openSlidesPptx(saveSlidesPptx(output,deck(t)),'m18-basics').document.slides[1]!.hidden,undefined);
});
test('M18 slide size preset changes only page size and all-hidden slideshow fails safely',()=>{
 const s=slidesFixture(),before=s.snapshot(),old=cloneData(deck(s).slides);
 s.execute(setSlideSizePreset(s.snapshot(),'portrait'));assert.deepEqual(deck(s).size,SLIDE_SIZE_PRESETS.portrait);assert.deepEqual(deck(s).slides,old);
 const reopened=openSlidesPptx(writeSlidesPptx(deck(s)),'m18-basics').document;assert.deepEqual(reopened.size,SLIDE_SIZE_PRESETS.portrait);
 for(const slide of deck(s).slides)s.execute(setSlideHidden(s.snapshot(),slide.id,true));
 assert.throws(()=>slideshowOrder(s.snapshot()));
 for(let i=0;i<4;i++)s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
