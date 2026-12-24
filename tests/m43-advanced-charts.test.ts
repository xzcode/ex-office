// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetChart,type SheetChartKind,type SheetsDocument} from '@office-ex/core';
import {addSheetChart,updateSheetChart,changeSheetChartKind,removeSheetChart,insertRows,renameSheet,setCells} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc,writeZip} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';
const range={row:1,column:1,rowCount:4,columnCount:3},one={...range,columnCount:2};
const d=()=>{const model=createDocument('sheets','m43');model.sheets[0]!.name='Sales';const rows=[['Month','Revenue','Margin'],[1,20,2],[2,30,3],[3,50,5]];rows.forEach((row,r)=>row.forEach((v,c)=>model.sheets[0]!.cells[(r+1)+':'+(c+1)]={value:typeof v==='number'?{kind:'number',value:v}:{kind:'string',value:v}}));return model;};
const book=(s:DocumentSession)=>s.snapshot().document as SheetsDocument;
const charts=(s:DocumentSession)=>book(s).sheets[0]!.charts!;
const create=(s:DocumentSession,kind:SheetChartKind,options:Parameters<typeof addSheetChart>[4]={})=>s.execute(addSheetChart(s.snapshot(),'sheet-1',kind==='pie'||kind==='doughnut'?one:range,kind,options));
test('M43 eight native chart types, chart source vectors and precise no-op roundtrip',()=>{
 const s=new DocumentSession(d());
 for(const kind of ['column','line','pie','bar','area','doughnut','scatter','combo'] as const)create(s,kind,kind==='doughnut'?{holeSize:65}:kind==='combo'?{comboColumnCount:1,secondaryAxis:{title:'Margin',minimum:0,maximum:6}}:{});
 assert.deepEqual(charts(s).map(c=>c.kind),['column','line','pie','bar','area','doughnut','scatter','combo']);
 const bytes=writeSheetsXlsx(book(s)),reopened=openSheetsXlsx(bytes,'m43');
 assert.deepEqual(reopened.document.sheets[0]!.charts,charts(s));assert.deepEqual(saveSheetsXlsx(bytes,reopened.document),bytes);
 const graph=reopened.native.chartGraphs.get('sheet-1')!;assert.equal(graph.typedParts.length,9);
 assert.throws(()=>writeLegacyXls(book(s)),/chart/i);
});
test('M43 native title, legend, labels, axis bounds and series colors, including secondary axes',()=>{
 const s=new DocumentSession(d());
 s.execute(addSheetChart(s.snapshot(),'sheet-1',range,'combo',{title:'Revenue & margin',legend:'bottom',dataLabels:true,xAxis:{title:'Month'},yAxis:{title:'Revenue',minimum:0,maximum:100,majorUnit:20},secondaryAxis:{title:'Margin',minimum:0,maximum:10,majorUnit:2},comboColumnCount:1},{anchor:{row:6,column:8,width:600*9525,height:320*9525},colors:['0066CC','CC3300']}));
 const chart=charts(s)[0]!,bytes=writeSheetsXlsx(book(s)),opened=openSheetsXlsx(bytes,'m43');
 assert.deepEqual(opened.document.sheets[0]!.charts![0],chart);
 const graph=opened.native.chartGraphs.get('sheet-1')!,xml=new TextDecoder().decode(openOpc(bytes).parts.get(graph.typedParts[1]!)!);
 assert.match(xml,/<barChart>/);assert.match(xml,/<lineChart>/);assert.match(xml,/<axPos val="r"\/>/);assert.match(xml,/<axId val="200"\/>/);assert.match(xml,/<showVal val="1"\/>/);assert.match(xml,/Revenue &amp; margin/);assert.match(xml,/0066CC/);
});
test('M43 chart property edits, movement, reconfiguration and undo retain source ranges',()=>{
 const s=new DocumentSession(d());create(s,'column');const original=structuredClone(charts(s)[0]!);
 const next:SheetChart={...original,kind:'area',title:'New title',legend:'none',dataLabels:true,anchor:{...original.anchor,row:7,column:9,width:4000000},series:original.series.map((x,i)=>({...x,color:i?'CC3300':'0066CC'}))};
 s.execute(updateSheetChart(s.snapshot(),'sheet-1',0,next));assert.deepEqual(charts(s)[0],next);
 s.undo();assert.deepEqual(charts(s)[0],original);s.redo();assert.deepEqual(charts(s)[0],next);
 s.execute(changeSheetChartKind(s.snapshot(),'sheet-1',0,'combo'));assert.equal(charts(s)[0]!.comboColumnCount,1);
 s.execute(updateSheetChart(s.snapshot(),'sheet-1',0,{...charts(s)[0]!,secondaryAxis:{title:'Rate'}}));
 s.execute(changeSheetChartKind(s.snapshot(),'sheet-1',0,'line'));assert.equal(charts(s)[0]!.secondaryAxis,undefined);assert.equal(charts(s)[0]!.comboColumnCount,undefined);
 assert.deepEqual(charts(s)[0]!.categories,original.categories);
});
test('M43 numeric scatter axis, doughnut geometry and invalid property protection',()=>{
 const s=new DocumentSession(d());create(s,'scatter',{xAxis:{title:'X',minimum:0,maximum:4,majorUnit:1},yAxis:{minimum:0,maximum:60},dataLabels:true});
 const roundtrip=openSheetsXlsx(writeSheetsXlsx(book(s)),'m43');
 assert.deepEqual(roundtrip.document.sheets[0]!.charts,charts(s));
 assert.throws(()=>updateSheetChart(s.snapshot(),'sheet-1',0,{...charts(s)[0]!,yAxis:{minimum:10,maximum:0}}),/axis limits/i);
 assert.throws(()=>updateSheetChart(s.snapshot(),'sheet-1',0,{...charts(s)[0]!,xAxis:{majorUnit:0}}),/axis/i);
 assert.throws(()=>create(s,'doughnut',{holeSize:5}),/integer/i);
 assert.throws(()=>addSheetChart(s.snapshot(),'sheet-1',one,'combo'),/integer/i);
 validateCatalogs();
});
test('M43 source-backed edit preserves advanced graph bytes; chart changes and structure rewrite update native refs',()=>{
 const s=new DocumentSession(d());create(s,'combo',{comboColumnCount:1,secondaryAxis:{title:'Margin'},title:'Original',legend:'top'});
 const bytes=writeSheetsXlsx(book(s)),o=openSheetsXlsx(bytes,'m43'),g=o.native.chartGraphs.get('sheet-1')!;
 const orig=openOpc(bytes);s.execute(setCells(s.snapshot(),'sheet-1',[{row:2,column:2,cell:{value:{kind:'number',value:60}}}]));
 let saved=saveSheetsXlsx(bytes,book(s));
 for(const path of g.parts)assert.deepEqual(openOpc(saved).parts.get(path),orig.parts.get(path),path);
 s.execute(updateSheetChart(s.snapshot(),'sheet-1',0,{...charts(s)[0]!,title:'Updated',dataLabels:true}));
 s.execute(insertRows(s.snapshot(),'sheet-1',2,1));s.execute(renameSheet(s.snapshot(),'sheet-1','New Sales'));
 saved=saveSheetsXlsx(saved,book(s));const r=openSheetsXlsx(saved,'m43');assert.deepEqual(r.document.sheets[0]!.charts,charts(s));assert.equal(r.document.sheets[0]!.charts![0]!.title,'Updated');
 const path=r.native.chartGraphs.get('sheet-1')!.typedParts[1]!,xml=new TextDecoder().decode(openOpc(saved).parts.get(path)!);
 assert.match(xml,/New Sales/);assert.match(xml,/\$A\$3:\$A\$5/);
 s.execute(removeSheetChart(s.snapshot(),'sheet-1',0));assert.equal(openSheetsXlsx(saveSheetsXlsx(saved,book(s)),'m43').native.chartGraphs.size,0);
});
test('M43 opaque graph properties remain protected, not silently discarded',()=>{
 const s=new DocumentSession(d());create(s,'scatter',{xAxis:{minimum:0,maximum:5}});
 const bytes=writeSheetsXlsx(book(s)),opened=openSheetsXlsx(bytes,'m43'),path=opened.native.chartGraphs.get('sheet-1')!.typedParts[1]!;
 const parts=new Map(openOpc(bytes).parts),content=new TextDecoder().decode(parts.get(path)!);
 parts.set(path,new TextEncoder().encode(content.replace('<orientation val="minMax"/>','<logBase val="10"/><orientation val="minMax"/>')));
 assert.throws(()=>openSheetsXlsx(writeZip(parts),'m43'),/unsupported chart element/i);
});
