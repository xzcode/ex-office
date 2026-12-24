// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetsDocument,type PivotScalar} from '@office-ex/core';
import {createPivotTable,updatePivotTable,removePivotTable,preparePivotEdit,pivotLayout,refreshPivotTable,projectPivot,validatePivotProfile,readPivotSource,setCells,pasteTsv,insertRows,renameSheet,moveSheet,WorkbookCalculator,type PivotLayout} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc,writeZip} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const s=(value:string):PivotScalar=>({kind:'string',value});
const n=(value:number):PivotScalar=>({kind:'number',value});
function fixture():SheetsDocument{
 const d=createDocument('sheets','m42-pivots');d.sheets[0]!.name='Sales';
 const rows=[['Region','Product','Amount','Year'],['East','A',10,2025],['West','A',20,2025],['East','B',30,2025],['East','A',40,2026],['West','B',50,2026]];
 rows.forEach((row,r)=>row.forEach((v,c)=>d.sheets[0]!.cells[(r+1)+':'+(c+1)]={value:typeof v==='number'?n(v):s(v)}));
 return d;
}
const layout:PivotLayout={name:'PivotTable1',sourceSheetId:'sheet-1',source:{row:1,column:1,rowCount:6,columnCount:4},rowField:0,columnField:1,valueField:2,aggregate:'sum',caption:'Sum of Amount',totalCaption:'Grand Total',allCaption:'(All)',blankCaption:'(blank)',row:1,column:1};
const doc=(session:DocumentSession)=>session.snapshot().document as SheetsDocument;
const output=(session:DocumentSession)=>doc(session).sheets.find(sh=>sh.pivot)!;
const cell=(sh:SheetsDocument['sheets'][number],r:number,c:number)=>sh.cells[r+':'+c]?.value;
function create(session:DocumentSession,p:PivotLayout=layout){session.execute(createPivotTable(session.snapshot(),'sheet-2',p,'Pivot'));}
test('M42 typed local source, native row/column groups and grand totals',()=>{
 const d=fixture(),p=projectPivot(d,layout);
 assert.deepEqual(p.source.headers,['Region','Product','Amount','Year']);
 assert.deepEqual(p.rowItems,[0,1]);assert.deepEqual(p.columnItems,[0,1]);
 assert.deepEqual(p.output,{row:1,column:1,rowCount:5,columnCount:4});
 const session=new DocumentSession(d);create(session);const sh=output(session);
 assert.deepEqual(cell(sh,3,2),n(50));assert.deepEqual(cell(sh,3,3),n(30));assert.deepEqual(cell(sh,3,4),n(80));
 assert.deepEqual(cell(sh,4,2),n(20));assert.deepEqual(cell(sh,4,3),n(50));assert.deepEqual(cell(sh,5,4),n(150));validatePivotProfile(doc(session));
 assert.deepEqual(doc(session).sheets[0],d.sheets[0]);
});
test('M42 five aggregates and selected report filter',()=>{
 for(const [aggregate,total]of [['sum',60],['count',3],['average',20],['min',10],['max',30]] as const){
  const session=new DocumentSession(fixture());create(session,{...layout,filterField:3,filterValue:n(2025),aggregate,caption:aggregate+' of Amount'});
  const sh=output(session);assert.deepEqual(cell(sh,1,1),s('Year'));assert.deepEqual(cell(sh,1,2),n(2025));assert.deepEqual(cell(sh,7,4),n(total));
 }
});
test('M42 source edit refreshes same transaction; undo restores both source and totals',()=>{
 const session=new DocumentSession(fixture());create(session);const before=session.snapshot();
 const command=preparePivotEdit(before,setCells(before,'sheet-1',[{row:2,column:3,cell:{value:n(110)}}]));
 session.execute(command);
 assert.deepEqual(cell(output(session),5,4),n(250));assert.deepEqual(cell(doc(session).sheets[0]!,2,3),n(110));
 session.undo();assert.deepEqual(session.snapshot().document,before.document);session.redo();assert.deepEqual(cell(output(session),5,4),n(250));
 assert.throws(()=>preparePivotEdit(session.snapshot(),setCells(session.snapshot(),'sheet-2',[{row:3,column:2,cell:{value:n(0)}}])),/pivot output/i);
 assert.throws(()=>insertRows(session.snapshot(),'sheet-1',2),/dependent pivot/i);
});
test('M42 field reconfigure, output expansion collision, explicit refresh and remove',()=>{
 const session=new DocumentSession(fixture());create(session,{...layout,columnField:undefined});
 assert.deepEqual(cell(output(session),4,2),n(150));
 session.execute(updatePivotTable(session.snapshot(),'sheet-2',{...layout,aggregate:'average',caption:'Average of Amount'}));
 assert.deepEqual(cell(output(session),5,4),n(30));
 session.execute(refreshPivotTable(session.snapshot(),'sheet-2'));const before=session.snapshot();
 session.execute(removePivotTable(before,'sheet-2'));assert.equal(doc(session).sheets[1]!.pivot,undefined);assert.deepEqual(doc(session).sheets[1]!.cells,{});session.undo();assert.deepEqual(session.snapshot().document,before.document);
 const same=new DocumentSession(fixture());assert.throws(()=>createPivotTable(same.snapshot(),'sheet-1',layout),/overlaps|overwrite/i);
 const narrow=new DocumentSession(fixture());create(narrow,{...layout,columnField:undefined});narrow.execute(setCells(narrow.snapshot(),'sheet-2',[{row:1,column:3,cell:{value:s('Keep')}}]));
 assert.throws(()=>updatePivotTable(narrow.snapshot(),'sheet-2',layout),/overwrite/i);
});
test('M42 invalid source and stale cache protected rather than silently overwritten',()=>{
 const d=fixture(),session=new DocumentSession(d);create(session);
 assert.throws(()=>preparePivotEdit(session.snapshot(),setCells(session.snapshot(),'sheet-1',[{row:2,column:3,cell:{value:{kind:'formula',source:'=1+1'}}}])),/literal/i);
 const stale=structuredClone(doc(session));stale.sheets[1]!.cells['3:2']= {value:n(99)};
 assert.throws(()=>writeSheetsXlsx(stale),/pivot output values/i);
 assert.throws(()=>writeLegacyXls(doc(session)),/pivot/i);
 const invalid=fixture();invalid.sheets[0]!.cells['1:2']={value:s('region')};assert.throws(()=>readPivotSource(invalid,'sheet-1',layout.source),/headers/i);
});
test('M42 real native cache/table relationships, edit/refresh, preservation, remove and re-add',()=>{
 const session=new DocumentSession(fixture());create(session,{...layout,filterField:3,filterValue:n(2025)});
 const d=doc(session),bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId);
 assert.deepEqual(opened.document.sheets[1]!.pivot,d.sheets[1]!.pivot);
 assert.equal(opened.native.pivotGraphs.size,1);assert.equal(opened.native.conversionBlocked,true);assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 const original=openOpc(bytes),graph=opened.native.pivotGraphs.get('sheet-2')!;
 assert.equal(graph.typedParts.length,3);
 const edit=new DocumentSession(opened.document);edit.execute(preparePivotEdit(edit.snapshot(),setCells(edit.snapshot(),'sheet-1',[{row:7,column:1,cell:{value:s('Unrelated')}}])));
 let edited=saveSheetsXlsx(bytes,doc(edit)),parts=openOpc(edited).parts;
 for(const p of graph.parts)assert.deepEqual(parts.get(p),original.parts.get(p),p);
 edit.execute(preparePivotEdit(edit.snapshot(),setCells(edit.snapshot(),'sheet-1',[{row:2,column:3,cell:{value:n(100)}}])));
 const refreshed=saveSheetsXlsx(edited,doc(edit)),reopened=openSheetsXlsx(refreshed,d.documentId);
 assert.deepEqual(reopened.document.sheets[1]!.cells['7:4']!.value,n(150));assert.equal(reopened.native.pivotGraphs.size,1);
 edit.execute(removePivotTable(edit.snapshot(),'sheet-2'));const removed=saveSheetsXlsx(refreshed,doc(edit)),r=openSheetsXlsx(removed,d.documentId);assert.equal(r.native.pivotGraphs.size,0);assert.ok(![...openOpc(removed).parts.keys()].some(k=>k.includes('pivotCache')||k.includes('pivotTables')));
 const fresh=new DocumentSession(fixture()),plain=writeSheetsXlsx(doc(fresh));create(fresh);const added=saveSheetsXlsx(plain,doc(fresh));assert.equal(openSheetsXlsx(added,d.documentId).native.pivotGraphs.size,1);
 const broken=new Map(original.parts),cache=graph.typedParts[1]!,raw=new TextDecoder().decode(broken.get(cache)!);broken.set(cache,new TextEncoder().encode(raw.replace('recordCount="5"','recordCount="4"')));
 assert.throws(()=>openSheetsXlsx(writeZip(broken),d.documentId),/pivot/i);
});
