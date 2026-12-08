// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession} from '@office-ex/core';
import {createDataTable,removeDataTable,setNativeAutoFilter,clearNativeAutoFilter,filterDataRows,setCells,sortDataRows,insertRows,type WorkbookSnapshot} from '@office-ex/sheets';
import {openSheetsXlsx,writeSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const id='sheet-1',rg={row:1,column:1,rowCount:4,columnCount:2};
function fixture(){
 const d=createDocument('sheets','native-data');
 d.sheets[0]!.cells={'1:1':{value:{kind:'string',value:'Region'}},'1:2':{value:{kind:'string',value:'Amount'}},'2:1':{value:{kind:'string',value:'East'}},'2:2':{value:{kind:'number',value:10}},'3:1':{value:{kind:'string',value:'West'}},'3:2':{value:{kind:'number',value:30}},'4:1':{value:{kind:'string',value:'East'}},'4:2':{value:{kind:'number',value:20}}};
 return new DocumentSession(d);
}
function book(s:DocumentSession):WorkbookSnapshot{const d=s.snapshot().document;assert.equal(d.kind,'sheets');return d;}
test('Native worksheet filter persists criteria and derived hidden rows, clears without losing values',()=>{
 const s=fixture();s.execute(setNativeAutoFilter(s.snapshot(),id,rg,[{column:1,operator:'equal',value:'East'},{column:2,operator:'greater',value:'15'}]));
 const data=book(s),bytes=writeSheetsXlsx(data),opened=openSheetsXlsx(bytes,data.documentId,data.title);
 assert.deepEqual(opened.document.sheets[0]!.autoFilter,data.sheets[0]!.autoFilter);
 assert.deepEqual(opened.document.sheets[0]!.rows,{});
 assert.deepEqual([...filterDataRows(s.snapshot(),id,data.sheets[0]!.autoFilter!).hidden],[2,3]);
 assert.match(new TextDecoder().decode(opened.native.opc.parts.get('xl/worksheets/sheet1.xml')!),/<row r="2" hidden="1"/);
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 const next=new DocumentSession(opened.document);
 next.execute(clearNativeAutoFilter(next.snapshot(),id));
 const output=saveSheetsXlsx(bytes,book(next)),reopened=openSheetsXlsx(output,data.documentId,data.title);
 assert.equal(reopened.document.sheets[0]!.autoFilter,undefined);
 assert.equal(reopened.document.sheets[0]!.cells['3:2']!.value.kind,'number');
 assert.doesNotMatch(new TextDecoder().decode(reopened.native.opc.parts.get('xl/workbook.xml')!),/_FilterDatabase/);
 assert.throws(()=>writeLegacyXls(data));
});
test('Basic Excel table graph roundtrips, header rename updates table XML, filtered values survive, conversion removes graph',()=>{
 const s=fixture();s.execute(createDataTable(s.snapshot(),id,rg));
 const data=book(s),bytes=writeSheetsXlsx(data),opened=openSheetsXlsx(bytes,data.documentId,data.title);
 assert.deepEqual(opened.document.sheets[0]!.tables,data.sheets[0]!.tables);
 const table=opened.document.sheets[0]!.tables![0]!;
 assert.equal(table.name,'Table1');assert.equal(opened.native.tableGraphs.size,1);
 const next=new DocumentSession(opened.document);
 next.execute(setCells(next.snapshot(),id,[{row:1,column:2,cell:{value:{kind:'string',value:'Revenue'}}}]));
 next.execute(setNativeAutoFilter(next.snapshot(),id,rg,[{column:1,operator:'contains',value:'East'}]));
 const saved=saveSheetsXlsx(bytes,book(next)),read=openSheetsXlsx(saved,data.documentId,data.title);
 assert.equal(read.document.sheets[0]!.tables![0]!.columns[1]!.name,'Revenue');
 assert.equal(read.document.sheets[0]!.autoFilter?.tableId,table.id);
 assert.deepEqual([...filterDataRows({document:read.document,revision:0,contentId:''},id,read.document.sheets[0]!.autoFilter!).hidden],[3]);
 const third=new DocumentSession(read.document);
 third.execute(clearNativeAutoFilter(third.snapshot(),id));
 third.execute(removeDataTable(third.snapshot(),id,table.id));
 const converted=openSheetsXlsx(saveSheetsXlsx(saved,book(third)),data.documentId,data.title);
 assert.equal(converted.document.sheets[0]!.tables,undefined);assert.equal(converted.native.tableGraphs.size,0);
 assert.equal(converted.document.sheets[0]!.cells['1:2']!.value.kind,'string');
 assert.equal(converted.native.opc.parts.has('xl/worksheets/_rels/sheet1.xml.rels'),false);
});
test('Native table and filter invalid operations are atomic',()=>{
 const s=fixture();s.execute(createDataTable(s.snapshot(),id,rg));const before=s.snapshot();
 assert.throws(()=>s.execute(setCells(before,id,[{row:1,column:2,cell:{value:{kind:'string',value:'Region'}}}])));
 assert.throws(()=>insertRows(before,id,2,1));assert.deepEqual(s.snapshot(),before);
 assert.throws(()=>sortDataRows(before,id,{range:{row:1,column:1,rowCount:4,columnCount:1},keys:[{column:1,descending:false}],header:true}));
 s.execute(sortDataRows(before,id,{range:rg,keys:[{column:2,descending:true}],header:true}));assert.equal((book(s).sheets[0]!.cells['2:2']!.value as {value:number}).value,30);
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('Cell-only saves preserve unchanged native table relationship and XML parts',()=>{
 const s=fixture();s.execute(createDataTable(s.snapshot(),id,rg));
 const b=book(s),bytes=writeSheetsXlsx(b),opened=openSheetsXlsx(bytes,b.documentId,b.title),next=new DocumentSession(opened.document);
 next.execute(setCells(next.snapshot(),id,[{row:4,column:2,cell:{value:{kind:'number',value:99}}}]));
 const output=openOpc(saveSheetsXlsx(bytes,book(next)));
 for(const path of opened.native.tableGraphs.get(id)!.parts)assert.deepEqual(output.parts.get(path),opened.native.opc.parts.get(path));
});
