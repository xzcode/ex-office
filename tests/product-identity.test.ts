// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {OFFICE_PRODUCT_NAME,officeEditorKind,officeEditorName,isOfficeEditorKind,OFFICE_EDITOR_FORMATS,OFFICE_EDITOR_APP_IDS,OFFICE_EDITOR_BRANDS} from '@office-ex/contracts';
test('EX Office public identity distinguishes the six native formats without renaming internal format IDs',()=>{
 assert.equal(OFFICE_PRODUCT_NAME,'EX Office');
 for(const [ext,kind,name] of [['DOC','writer','EX DOC'],['docx','writer','EX DOC'],['xls','sheets','EX XLS'],['XLSX','sheets','EX XLS'],['ppt','slides','EX PPT'],['PPTX','slides','EX PPT']] as const){
  assert.equal(officeEditorKind('文件.'+ext),kind);assert.equal(officeEditorName(kind),name);assert.equal(isOfficeEditorKind(kind),true);
 }
 for(const name of ['Draft.oex','Preview.pdf','unknown','docx.exe'])assert.equal(officeEditorKind(name),undefined);
 assert.deepEqual(OFFICE_EDITOR_BRANDS,{writer:'doc-ex',sheets:'xls-ex',slides:'ppt-ex'});
 assert.equal(officeEditorName(),'EX Office');assert.equal(isOfficeEditorKind('pdf'),false);
});

test('Independent launch selectors are bounded and use native modern formats',async()=>{
 const {commandLineEditor,commandLineFiles,editorLaunchRequest}=await import('../apps/desktop/src/ipc-policy.js');
 const {resolve}=await import('node:path');
 for(const kind of ['writer','sheets','slides'] as const){
  assert.equal(commandLineEditor(['electron','apps/desktop','--ex-editor='+kind],true),kind);
  assert.deepEqual(editorLaunchRequest(kind),{kind,format:OFFICE_EDITOR_FORMATS[kind]});
  assert.equal(OFFICE_EDITOR_APP_IDS[kind],'com.officex.preview.'+kind);
 }
 assert.equal(commandLineEditor(['app','file.docx'],false),undefined);
 assert.deepEqual(commandLineFiles(['app','--ex-editor=writer','My data.xlsx'],false,process.cwd()),[resolve('My data.xlsx')]);
 for(const flags of [['--ex-editor=pdf'],['--ex-editor'],['--ex-editor=writer','--ex-editor=sheets'],['--ex-editor=../../bad']])assert.throws(()=>commandLineEditor(['app',...flags],false));
});
