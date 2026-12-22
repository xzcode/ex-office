// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type WriterDocument,type Paragraph,type SheetsDocument} from '@office-ex/core';
import {copyWriterTextFormat,formatWriterRange,locateParagraph} from '@office-ex/writer';
import {suggestAutoSum,setCells,WorkbookCalculator} from '@office-ex/sheets';
import {writeWriterDocx,openWriterDocx,writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyDoc,openLegacyDoc,writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
const range=(id:string,start:number,end:number)=>({anchor:{paragraphId:id,offset:start},focus:{paragraphId:id,offset:end}});
const color={kind:'rgba' as const,red:120,green:30,blue:55,alpha:255};
function writerFixture(modern:boolean){
 const d=createDocument('writer','m20-writer');
 d.sections[0]!.blocks=[
 {type:'paragraph',id:'source',runs:[{type:'text',id:'sr',text:'Styled',style:{fontFamily:'Arial',fontSize:228600,bold:true,italic:false,underline:true,color,...(modern?{writerUnderlineStyle:'double' as const,writerStrike:true,writerHighlight:'yellow' as const}:{})}}]},
 {type:'paragraph',id:'target',style:{alignment:'center'},runs:[{type:'text',id:'tr',text:'Target',style:{italic:true,bold:false,language:'fr-FR'}}]}];
 return d;
}
for(const modern of [true,false])test('M20 copy/apply visual text format preserves text, paragraph layout, language and native '+(modern?'DOCX':'DOC'),()=>{
 const s=new DocumentSession(writerFixture(modern),{saved:true}),before=s.snapshot();
 const style=copyWriterTextFormat(before,range('source',0,6),!modern);
 assert.equal(style.language,undefined);assert.equal(style.italic,false);assert.equal(style.bold,true);assert.deepEqual(style.color,color);
 assert.equal(style.writerUnderlineStyle,modern?'double':undefined);
 assert.deepEqual(s.snapshot(),before);assert.equal(s.historyUsage.items,0);
 s.execute(formatWriterRange(before,range('target',0,6),style,'brush'));
 const p=locateParagraph(s.snapshot(),'target').paragraph,r=p.runs[0]!;assert.equal(r.type,'text');
 assert.equal(r.text,'Target');assert.equal(p.style?.alignment,'center');assert.equal(r.style?.language,'fr-FR');assert.equal(r.style?.bold,true);assert.equal(r.style?.italic,false);assert.equal(r.style?.fontSize,228600);
 const d=s.snapshot().document as WriterDocument,read=modern?openWriterDocx(writeWriterDocx(d),d.documentId,d.title):openLegacyDoc(writeLegacyDoc(d),d.documentId,d.title);
 const target=read.document.sections[0]!.blocks[1] as Paragraph;
 assert.equal(target.style?.alignment,'center');const run=target.runs[0]!;assert.equal(run.type,'text');assert.equal(run.text,'Target');assert.equal(run.style?.bold,true);assert.equal(run.style?.italic,false);assert.equal(run.style?.underline,true);
 assert.equal(run.style?.writerUnderlineStyle,modern?'double':undefined);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
 assert.throws(()=>copyWriterTextFormat(before,range('source',1,1),!modern));
});
function sheetFixture(){
 const d=createDocument('sheets','m20-sheets');
 d.sheets[0]!.cells={'1:1':{value:{kind:'string',value:'Header'}},'2:1':{value:{kind:'number',value:4}},'3:1':{value:{kind:'formula',source:'=A2*2'}},'5:2':{value:{kind:'number',value:3}},'5:3':{value:{kind:'number',value:5}},'8:1':{value:{kind:'number',value:99}}};
 return d;
}
test('M20 AutoSum chooses adjacent numeric/formula column or row; preview is pure, commit is native and undoable',()=>{
 const s=new DocumentSession(sheetFixture(),{saved:true}),before=s.snapshot();
 const down=suggestAutoSum(before,'sheet-1',4,1),across=suggestAutoSum(before,'sheet-1',5,4);
 assert.deepEqual(down,{source:'=SUM(A2:A3)',range:{row:2,column:1,rowCount:2,columnCount:1}});
 assert.equal(across.source,'=SUM(B5:C5)');
 assert.equal(suggestAutoSum(before,'sheet-1',9,1).source,'=SUM(A8:A8)');
 assert.deepEqual(s.snapshot(),before);assert.throws(()=>suggestAutoSum(before,'sheet-1',2,1));assert.throws(()=>suggestAutoSum(before,'sheet-1',1,3));
 s.execute(setCells(before,'sheet-1',[{row:4,column:1,cell:{value:{kind:'formula',source:down.source}}}]));
 const d=s.snapshot().document as SheetsDocument;
 for(const book of [openSheetsXlsx(writeSheetsXlsx(d),d.documentId,d.title).document,openLegacyXls(writeLegacyXls(d),d.documentId,d.title).document]){
  assert.deepEqual(new WorkbookCalculator().calculate(book).get(book.sheets[0]!.id,4,1).value,{kind:'number',value:12});
 }
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M20 AutoSum rejects hidden cells, merged destinations and active filters',()=>{
 const hidden=sheetFixture();hidden.sheets[0]!.rows['2']={hidden:true};
 assert.throws(()=>suggestAutoSum(new DocumentSession(hidden).snapshot(),'sheet-1',4,1));
 const merged=sheetFixture();merged.sheets[0]!.merges=[{row:4,column:1,rowCount:1,columnCount:2}];
 assert.throws(()=>suggestAutoSum(new DocumentSession(merged).snapshot(),'sheet-1',4,1));
 const filtered=sheetFixture();filtered.sheets[0]!.autoFilter={range:{row:1,column:1,rowCount:3,columnCount:1},criteria:[{column:1,operator:'greater',value:'0'}]};
 assert.throws(()=>suggestAutoSum(new DocumentSession(filtered).snapshot(),'sheet-1',4,1));
});
