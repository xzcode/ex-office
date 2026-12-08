// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {inspectForEditor,prepareSheetsSave,prepareWriterDocxSave,prepareSlidesSave,prepareCompatibleOfficeSave,serializeDraft} from '@office-ex/format-service';
import {DocumentSession} from '@office-ex/core';
import {setCells,clearNativeAutoFilter,createDataTable,setNativeAutoFilter} from '@office-ex/sheets';
import {replaceWriterText} from '@office-ex/writer';
import {replacePresentationText} from '@office-ex/slides';
const dir=process.argv[2];
for(const stem of ['native-filter','native-table']){
 const source=await readFile(join(dir,stem+'.xlsx')),id=stem;
 const view=await inspectForEditor(source,stem+'.xlsx',id);
 assert.ok(view.editableSheets&&!view.report.readOnly,stem+': '+view.semanticFailure?.detail);
 const s=new DocumentSession(view.editableSheets,{saved:true});
 s.execute(setCells(s.snapshot(),'sheet-1',[{row:4,column:2,cell:{value:{kind:'number',value:99}}}]));
 const updated=prepareSheetsSave('xlsx',serializeDraft(s.snapshot().document),id,source);
 await writeFile(join(dir,stem+'-edited.xlsx'),updated);
 s.execute(clearNativeAutoFilter(s.snapshot(),'sheet-1'));
 await writeFile(join(dir,stem+'-cleared.xlsx'),prepareSheetsSave('xlsx',serializeDraft(s.snapshot().document),id,updated));
 assert.deepEqual(await readFile(join(dir,stem+'.xlsx')),source);
 console.log('Independent XLSX original-save profile passed:',stem);
}
for(const ext of ['docx','pptx']){
 const name='m9-text.'+ext,source=await readFile(join(dir,name)),id='m9-text-'+ext;
 const view=await inspectForEditor(source,name,id);
 const model=ext==='docx'?view.editableWriter??view.editableCopy?.document:view.editableSlides??view.editableCopy?.document;
 assert.ok(model&&(view.sourceOverlay||!view.report.readOnly),ext+' original-save profile: '+view.semanticFailure?.detail);
 const s=new DocumentSession(model,{saved:true});let i=0;const ids=()=> 'm9-interop-'+(++i);
 const plan=ext==='docx'?replaceWriterText(s.snapshot(),{query:'Alpha'},'Beta',ids):replacePresentationText(s.snapshot(),{query:'Alpha'},'Beta',ids);
 assert.equal(plan.changed,3);assert.ok(plan.command);s.execute(plan.command);
 const snapshot=s.snapshot().document;
 const result=view.sourceOverlay?prepareCompatibleOfficeSave(ext,new TextEncoder().encode(JSON.stringify({mode:'source-overlay',documentId:id,document:snapshot})),id,source):ext==='docx'?prepareWriterDocxSave(serializeDraft(snapshot),id,source):prepareSlidesSave('pptx',serializeDraft(snapshot),id,source);
 await writeFile(join(dir,'m9-text-edited.'+ext),result);
 assert.deepEqual(await readFile(join(dir,name)),source);console.log('Independent original-format text replace passed:',ext);
}
