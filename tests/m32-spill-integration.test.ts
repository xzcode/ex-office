// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,patchCommand} from '@office-ex/core';
import {WorkbookCalculator,formatCell,exportTsv,summarizeSelection,setCells,formatCells,clearCells,pasteCellsSpecial,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,createCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {blockedSpillEdit} from '../packages/ui/src/sheets-spill-edits.js';
import {evaluateFormulaArgumentPreview} from '../packages/ui/src/sheets-formula-preview-evaluator.js';
const n=(value:number)=>({value:{kind:'number' as const,value}}),f=(source:string)=>({value:{kind:'formula' as const,source}});
function fixture(){const d=createDocument('sheets','spills');d.sheets[0]!.cells['1:1']=f('=SEQUENCE(2,2)');return d;}
test('Derived values participate in formatting, TSV, statistics and values-only paste without becoming source',()=>{
 const d=fixture(),session=new DocumentSession(d),calculation=new WorkbookCalculator().calculate(d),range={row:1,column:1,rowCount:2,columnCount:2};
 assert.equal(formatCell(undefined,calculation.get('sheet-1',2,2)),'4');assert.equal(exportTsv(d,'sheet-1',range,{calculation}),'1\t2\r\n3\t4');
 const small=summarizeSelection(d,'sheet-1',range,calculation.cells),large=summarizeSelection(d,'sheet-1',{...range,rowCount:1048576},calculation.cells);assert.deepEqual(small,large);assert.equal(small.numericCount,4);assert.equal(small.sum,10);
 session.execute(pasteCellsSpecial(session.snapshot(),'sheet-1',range,'sheet-1',4,1,'values',{revision:0,get:calculation.get}));const changed=session.snapshot().document;assert.equal(changed.kind,'sheets');assert.deepEqual(changed.sheets[0]!.cells['5:2'],n(4));assert.equal(changed.sheets[0]!.cells['2:2'],undefined);
 session.undo();assert.deepEqual(session.snapshot().document,d);
});
test('Spill content writes require the owning anchor in the same operation; independent formatting remains editable',()=>{
 const d=fixture(),session=new DocumentSession(d),snapshot=session.snapshot(),calc=new WorkbookCalculator().calculate(d);
 assert.deepEqual(blockedSpillEdit(snapshot,setCells(snapshot,'sheet-1',[{row:2,column:2,cell:n(9)}]),calc.cells),{sheetId:'sheet-1',row:1,column:1});
 assert.equal(blockedSpillEdit(snapshot,formatCells(snapshot,'sheet-1',{row:2,column:2,rowCount:1,columnCount:1},{style:{bold:true}}),calc.cells),undefined);
 assert.equal(blockedSpillEdit(snapshot,clearCells(snapshot,'sheet-1',{row:1,column:1,rowCount:2,columnCount:2}),calc.cells),undefined);
 const replacement=setCells(snapshot,'sheet-1',[{row:1,column:1,cell:n(1)},{row:2,column:2,cell:n(4)}]);assert.equal(blockedSpillEdit(snapshot,replacement,calc.cells),undefined);
});
test('Worker transport retains obstruction geometry and invalidates geometry-only edits',()=>{
 const d=fixture();d.sheets[0]!.merges=[{row:2,column:1,rowCount:1,columnCount:2}];
 const packed=createWorkerCalculationUpdate(undefined,d,0),wire=unpackWorkerCalculationUpdate(packed),state=applyCalculationUpdate(undefined,wire);assert.deepEqual(state.document.sheets[0]!.merges,d.sheets[0]!.merges);assert.deepEqual(new WorkbookCalculator().calculate(state.document).get('sheet-1',1,1).value,{kind:'error',value:'#SPILL!'});
 const session=new DocumentSession(d);session.execute(patchCommand(session.snapshot(),'SHT-02',[{op:'set',path:['sheets',0,'merges'],value:[]} ]));const current=session.snapshot();assert.equal(current.document.kind,'sheets');const update=createCalculationUpdate(state,current.document,1);assert.equal(update.kind,'full');assert.deepEqual(new WorkbookCalculator().calculate(applyCalculationUpdate(state,update).document).get('sheet-1',2,2).value,{kind:'number',value:4});
 const invalid=structuredClone(packed);assert.equal(invalid.kind,'packed-full');const malformed={...invalid,sheets:invalid.sheets.map(s=>({...s,merges:[{row:0,column:1,rowCount:1,columnCount:2}]}))};assert.throws(()=>unpackWorkerCalculationUpdate(malformed),{code:'invalid'});
});
test('Wizard preview checks the isolated candidate for cycles and spill blockers and leaves the document unchanged',()=>{
 const d=createDocument('sheets','previews');d.sheets[0]!.cells['1:1']=f('=X1*2');d.sheets[0]!.cells['1:24']=n(3);d.sheets[0]!.cells['2:25']=n(99);const before=JSON.stringify(d);
 const job={sheetId:'sheet-1',row:1,column:24,locale:'en-US',maxRows:1048576,maxColumns:16384,source:'=SUM(A1,1)',functionSource:'=SUM(A1,1)',arguments:['A1','1']};
 assert.equal(evaluateFormulaArgumentPreview(d,job).formula.state,'error');
 const spill=evaluateFormulaArgumentPreview(d,{...job,source:'=SEQUENCE(2,2)',functionSource:'=SEQUENCE(2,2)',arguments:['2','2']});assert.equal(spill.formula.text,'#SPILL!');assert.equal(spill.function.valueType,'array');assert.equal(spill.function.rows,2);
 const scalar=evaluateFormulaArgumentPreview(d,{...job,source:'=ROUND(1.475,2)',functionSource:'=ROUND(1.475,2)',arguments:['1.475','2','']});assert.equal(scalar.formula.text,'1.48');assert.equal(scalar.arguments[2]?.state,'empty');assert.equal(JSON.stringify(d),before);
});
