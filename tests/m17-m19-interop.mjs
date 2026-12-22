// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {DocumentSession} from '@office-ex/core';
import {inspectForEditor,prepareSheetsSave,prepareSlidesSave,serializeDraft} from '@office-ex/format-service';
import {WorkbookCalculator,fillNumericSeries,duplicateSheet,pasteCellsSpecial} from '@office-ex/sheets';
import {setSlideHidden,setSlideSizePreset,setSlideObjectHidden,renameSlideObject} from '@office-ex/slides';
const root=process.argv[2],r=(row,column,rowCount=1,columnCount=1)=>({row,column,rowCount,columnCount});
const workbook=await readFile(join(root,'independent.xlsx'));
const w=await inspectForEditor(workbook,'independent.xlsx','m17-independent');assert.ok(w.editableSheets&&!w.report.readOnly,w.semanticFailure?.detail);
const s=new DocumentSession(w.editableSheets,{saved:true}),id=w.editableSheets.sheets[0].id;
s.execute(fillNumericSeries(s.snapshot(),id,r(1,1,4,1),2));
const version=s.snapshot(),calc=new WorkbookCalculator().calculate(version.document);
s.execute(pasteCellsSpecial(version,id,r(1,2),id,1,3,'values',{revision:version.revision,get:calc.get}));
s.execute(pasteCellsSpecial(s.snapshot(),id,r(1,1),id,1,3,'formats'));
s.execute(duplicateSheet(s.snapshot(),id,'M17 Copy','m17-copy'));
await writeFile(join(root,'independent-edited.xlsx'),prepareSheetsSave('xlsx',serializeDraft(s.snapshot().document),'m17-independent',workbook));
const pptx=await readFile(join(root,'independent.pptx'));
const v=await inspectForEditor(pptx,'independent.pptx','m18-independent');assert.ok(v.editableSlides&&!v.report.readOnly,v.semanticFailure?.detail);
const p=new DocumentSession(v.editableSlides,{saved:true});
p.execute(setSlideHidden(p.snapshot(),v.editableSlides.slides[1].id,true));
const hidden=prepareSlidesSave('pptx',serializeDraft(p.snapshot().document),'m18-independent',pptx);
await writeFile(join(root,'independent-hidden.pptx'),hidden);
p.execute(setSlideSizePreset(p.snapshot(),'portrait'));
await writeFile(join(root,'independent-portrait.pptx'),prepareSlidesSave('pptx',serializeDraft(p.snapshot().document),'m18-independent',pptx));
console.log('Native original XLSX and PPTX independent fixture operations saved');

const objectVisibility=new DocumentSession(v.editableSlides,{saved:true});
const first=v.editableSlides.slides[0];
objectVisibility.execute(setSlideObjectHidden(objectVisibility.snapshot(),first.id,[first.shapes[0].id],true));
await writeFile(join(root,'independent-object-hidden.pptx'),prepareSlidesSave('pptx',serializeDraft(objectVisibility.snapshot().document),'m18-independent',pptx));

const named=new DocumentSession(v.editableSlides,{saved:true});
named.execute(renameSlideObject(named.snapshot(),first.id,first.shapes[0].id,'M28 independent 名称'));
await writeFile(join(root,'independent-renamed.pptx'),prepareSlidesSave('pptx',serializeDraft(named.snapshot().document),'m18-independent',pptx));
