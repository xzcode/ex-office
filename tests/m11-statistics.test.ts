// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument} from '@office-ex/core';
import {WorkbookCalculator,summarizeSelection,parseFormula,formulaIsSupported} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
test('M11 statistical and text formulas calculate and reopen as XLSX',()=>{
 const d=createDocument('sheets','m11-stats'),s=d.sheets[0]!,id=s.id;
 const nums=[1,2,3,4,5];nums.forEach((v,i)=>{s.cells[(i+1)+':1']={value:{kind:'number',value:v}};s.cells[(i+1)+':2']={value:{kind:'number',value:2}};});
 const formulas=[
 ['MEDIAN(A1:A5)',3],['LARGE(A1:A5,2)',4],['SMALL(A1:A5,2)',2],['VAR(A1:A5)',2.5],['VARP(A1:A5)',2],['STDEV(A1:A5)',Math.sqrt(2.5)],['STDEVP(A1:A5)',Math.sqrt(2)],['SUMPRODUCT(A1:A5,B1:B5)',30],['EXACT("abc","ABC")',false],['SUBSTITUTE("a a a","a","b",2)','a b a'],['REPLACE("hello",2,3,"i")','hio'],['FIND("ll","hello")',3],['SEARCH("L?","hello")',3],['REPT("ab",3)','ababab']
 ] as const;
 formulas.forEach(([f],i)=>{assert.ok(formulaIsSupported(parseFormula('='+f)));s.cells[(i+1)+':3']={value:{kind:'formula',source:'='+f}};});
 const check=(doc:typeof d)=>{const result=new WorkbookCalculator().calculate(doc);formulas.forEach(([formula,expected],i)=>{const cell=result.get(doc.sheets[0]!.id,i+1,3);assert.equal(cell.state,'valid',formula);assert.equal(cell.value?.kind,typeof expected==='number'?'number':typeof expected==='boolean'?'boolean':'string');if(cell.value&&'value'in cell.value)assert.equal(cell.value.value,expected,formula);});};
 check(d);check(openSheetsXlsx(writeSheetsXlsx(d),d.documentId,d.title).document as typeof d);
});
test('M11 selection statistics omit filtered and hidden rows and stale formula results',()=>{
 const d=createDocument('sheets','stats-visible'),s=d.sheets[0]!;
 s.cells={'1:1':{value:{kind:'number',value:2}},'2:1':{value:{kind:'number',value:100}},'3:1':{value:{kind:'number',value:4}},'4:1':{value:{kind:'formula',source:'=A1+A3'}},'5:1':{value:{kind:'error',value:'#N/A'}}};
 const range={row:1,column:1,rowCount:1048576,columnCount:1},hidden=new Set([2]),calculated=new WorkbookCalculator().calculate(d);
 const stats=summarizeSelection(d,s.id,range,calculated.cells,hidden);
 assert.deepEqual(stats,{numericCount:3,nonempty:4,pending:0,errors:1,sum:12,mean:4,minimum:2,maximum:6,sampleDeviation:2});
 assert.equal(summarizeSelection(d,s.id,range,undefined,hidden).pending,1);
});
test('M14 sparse narrow-range traversal avoids unrelated rows and retains incremental invalidation',()=>{
 const d=createDocument('sheets','sparse-m14'),s=d.sheets[0]!;
 for(let r=1;r<=20000;r++)s.cells[r+':100']={value:{kind:'number',value:r}};
 s.cells['1:1']={value:{kind:'number',value:2}};s.cells['20000:2']={value:{kind:'number',value:5}};s.cells['1:3']={value:{kind:'formula',source:'=SUM(A1:B20000)'}};
 const calc=new WorkbookCalculator(),first=calc.calculate(d,{maxSteps:60000});
 assert.deepEqual(first.get(s.id,1,3).value,{kind:'number',value:7});
 const next=structuredClone(d);next.sheets[0]!.cells['20000:2']={value:{kind:'number',value:9}};
 const second=calc.calculate(next,{maxSteps:1000});
 assert.deepEqual(second.get(s.id,1,3).value,{kind:'number',value:11});assert.equal(second.computedCells,1);
 console.log('Sparse narrow range steps (cold / incremental):',first.steps,second.steps);
});
test('M11 chart kind change keeps anchors and series, with exact undo and native readback',async()=>{
 const {DocumentSession}=await import('@office-ex/core'),{addSheetChart,changeSheetChartKind}=await import('@office-ex/sheets');
 const d=createDocument('sheets','chart-kind'),sheet=d.sheets[0]!;
 sheet.cells={'1:1':{value:{kind:'string',value:'Name'}},'1:2':{value:{kind:'string',value:'Value'}},'2:1':{value:{kind:'string',value:'A'}},'2:2':{value:{kind:'number',value:10}}};
 const s=new DocumentSession(d),range={row:1,column:1,rowCount:2,columnCount:2};
 s.execute(addSheetChart(s.snapshot(),sheet.id,range,'column'));const before=s.snapshot();
 s.execute(changeSheetChartKind(before,sheet.id,0,'line'));
 const next=s.snapshot().document;assert.equal(next.kind,'sheets');
 const prior=before.document;assert.equal(prior.kind,'sheets');
 assert.deepEqual(next.sheets[0]!.charts![0],{...prior.sheets[0]!.charts![0],kind:'line'});
 const read=openSheetsXlsx(writeSheetsXlsx(next),d.documentId,d.title).document;
 assert.equal(read.sheets[0]!.charts![0]!.kind,'line');s.undo();assert.deepEqual(s.snapshot().document,prior);
});
