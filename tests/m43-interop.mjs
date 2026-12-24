// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {DocumentSession} from '@office-ex/core';
import {openSheetsXlsx,saveSheetsXlsx,writeSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {inspectForEditor} from '@office-ex/format-service';
import {addSheetChart,updateSheetChart,setCells} from '@office-ex/sheets';
const root=process.argv[2],input=new Uint8Array(await readFile(join(root,'advanced-external.xlsx')));
const o=openSheetsXlsx(input,'m43-external'),doc=o.document,charts=doc.sheets[0].charts;
assert.equal((await inspectForEditor(input,'advanced-external.xlsx','m43-external')).report.readOnly,false);
assert.deepEqual(charts.map(x=>x.kind),['bar','area','doughnut','scatter']);
assert.equal(charts[0].title,'Revenue by month');assert.equal(charts[0].legend,'bottom');assert.equal(charts[0].dataLabels,true);
assert.equal(charts[2].holeSize,65);assert.equal(charts[3].xAxis.maximum,4);
assert.deepEqual(saveSheetsXlsx(input,doc),input);
const session=new DocumentSession(doc),graph=o.native.chartGraphs.get('sheet-1'),before=openOpc(input);
session.execute(setCells(session.snapshot(),'sheet-1',[{row:2,column:2,cell:{value:{kind:'number',value:25}}}]));
const output=saveSheetsXlsx(input,session.snapshot().document);await writeFile(join(root,'external-edited.xlsx'),output);
for(const path of graph.parts)assert.deepEqual(openOpc(output).parts.get(path),before.parts.get(path),path);
session.execute(updateSheetChart(session.snapshot(),'sheet-1',0,{...charts[0],title:'Changed title',legend:'top',series:charts[0].series.map(s=>({...s,color:'228844'}))}));
const changed=saveSheetsXlsx(output,session.snapshot().document);await writeFile(join(root,'external-properties.xlsx'),changed);
assert.equal(openSheetsXlsx(changed,'m43-external').document.sheets[0].charts[0].title,'Changed title');
const source=new Uint8Array(await readFile(join(root,'plain.xlsx'))),fresh=new DocumentSession(openSheetsXlsx(source,'m43-generated').document);
const range={row:1,column:1,rowCount:4,columnCount:3},one={...range,columnCount:2};
for(const kind of ['column','line','pie','bar','area','doughnut','scatter','combo']){
 const settings={title:kind,legend:'bottom',dataLabels:true,...kind==='doughnut'?{holeSize:65}:{},...kind==='scatter'?{xAxis:{title:'Month',minimum:0,maximum:4,majorUnit:1}}:{},...kind==='combo'?{comboColumnCount:1,yAxis:{title:'Revenue',minimum:0,maximum:100,majorUnit:20},secondaryAxis:{title:'Margin',minimum:0,maximum:10,majorUnit:2}}:{}};
 fresh.execute(addSheetChart(fresh.snapshot(),'sheet-1',kind==='pie'||kind==='doughnut'?one:range,kind,settings,{colors:kind==='pie'||kind==='doughnut'?[]:['0066CC','CC3300']}));
}
const bytes=saveSheetsXlsx(source,fresh.snapshot().document);await writeFile(join(root,'generated.xlsx'),bytes);
assert.equal(openSheetsXlsx(bytes,'m43-generated').document.sheets[0].charts.length,8);
const bad=new Uint8Array(await readFile(join(root,'unsupported.xlsx')));
assert.equal((await inspectForEditor(bad,'unsupported.xlsx','m43-bad')).report.readOnly,true);
