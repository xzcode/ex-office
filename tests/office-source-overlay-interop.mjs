// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {inspectForEditor,prepareCompatibleOfficeSave} from '@office-ex/format-service';
import {recoverEditableOffice} from '@office-ex/ooxml';
const dir=process.argv[2];
for(const ext of ['xlsx','docx','pptx']){
 const path=join(dir,'overlay.'+ext),bytes=await readFile(path),id='source-'+ext;
 const v=await inspectForEditor(bytes,'overlay.'+ext,id);assert.ok(v.editableCopy,ext+' '+v.semanticFailure?.detail);assert.equal(v.sourceOverlay,true,ext+' source overlay admission: '+v.semanticFailure?.detail);
 const model=structuredClone(v.editableCopy.document);
 if(model.kind==='sheets')model.sheets[0].cells['1:1'].value={kind:'string',value:'Updated text'};
 else if(model.kind==='writer')model.sections[0].blocks[0].runs[0].text='Updated text';
 else model.slides[0].shapes[0].runs[0].text='Updated text';
 const out=prepareCompatibleOfficeSave(ext,new TextEncoder().encode(JSON.stringify({mode:'source-overlay',documentId:id,document:model})),id,bytes);
 await writeFile(join(dir,'overlay-edited.'+ext),out);assert.deepEqual(await readFile(path),bytes);
 const after=await inspectForEditor(out,'overlay-edited.'+ext,id);assert.ok(after.sourceOverlay||!after.report.readOnly);console.log('Source overlay '+ext+' edit and reopened source profile passed');
}
