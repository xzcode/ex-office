// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFile,writeFile} from 'node:fs/promises';
import {inspectForEditor,prepareSheetsSave,prepareWriterDocxSave,prepareSlidesSave,serializeDraft} from '@office-ex/format-service';
const dir=process.argv[2];
for(const ext of ['xlsx','docx','pptx']){
 const path=join(dir,'producer.'+ext),bytes=await readFile(path),id='copy-'+ext;
 const v=await inspectForEditor(bytes,'producer.'+ext,id);assert.equal(v.report.readOnly,true,ext+' original profile must still report its limitation');assert.ok(v.editableCopy,ext+' recovery: '+v.semanticFailure?.detail);
 const model=structuredClone(v.editableCopy.document);
 if(model.kind==='sheets'){assert.equal(model.sheets.length,3);assert.equal(model.sheets.reduce((n,s)=>n+Object.keys(s.cells).length,0),1470);model.sheets[0].cells['1:1'].value={kind:'string',value:'Updated header'};}
 if(model.kind==='writer'){const p=model.sections[0].blocks[0];assert.equal(p.type,'paragraph');p.runs[0].text='Updated linked text';}
 if(model.kind==='slides'){assert.equal(model.slides.length,3);const s=model.slides[0].shapes[0];assert.equal(s.type,'text');s.runs[0].text='Updated 1';}
 const draft=serializeDraft(model),out=model.kind==='sheets'?prepareSheetsSave('xlsx',draft,id):model.kind==='writer'?prepareWriterDocxSave(draft,id):prepareSlidesSave('pptx',draft,id);
 await writeFile(join(dir,'copy.'+ext),out);const reopened=await inspectForEditor(out,'copy.'+ext,id);assert.equal(reopened.report.readOnly,false,ext+' copy must use native profile: '+reopened.semanticFailure?.detail);assert.deepEqual(await readFile(path),bytes);
 console.log('Independent '+ext+' producer -> native editable copy -> native reopen',v.editableCopy.losses);
}
