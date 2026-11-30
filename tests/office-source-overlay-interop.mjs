// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {inspectForEditor,prepareCompatibleOfficeSave} from '@office-ex/format-service';
import {recoverEditableOffice} from '@office-ex/ooxml';
import {DocumentSession} from '@office-ex/core';
import {replaceParagraphRange} from '@office-ex/writer';
import {replaceShapeText} from '@office-ex/slides';
const dir=process.argv[2];
for(const ext of ['xlsx','docx','pptx']){
 const path=join(dir,'overlay.'+ext),bytes=await readFile(path),id='source-'+ext;
 const v=await inspectForEditor(bytes,'overlay.'+ext,id);assert.ok(v.editableCopy,ext+' '+v.semanticFailure?.detail);assert.equal(v.sourceOverlay,true,ext+' source overlay admission: '+v.semanticFailure?.detail);
 let model=structuredClone(v.editableCopy.document);
 if(model.kind==='sheets'){
  const c=model.sheets[0].cells['1:1'],rgb={kind:'rgba',red:22,green:88,blue:144,alpha:255};c.value={kind:'string',value:'Updated text'};
  c.style={...c.style,bold:true,italic:true,fontFamily:'Calibri',fontSize:177800,color:rgb,fill:rgb,alignment:'end',wrapText:true,diagonalBorder:{line:'mediumDashDot',color:rgb,up:true}};c.numberFormat='0.0000';model.sheets[0].cells['2:3'].value={kind:'number',value:50};
 }else if(model.kind==='writer'){
  model.sections[0].blocks[0].runs[0].text='Updated text';
  const session=new DocumentSession(model,{saved:true}),p=model.sections[0].blocks[2];session.execute(replaceParagraphRange(session.snapshot(),p.id,3,9,'X','interop-cross-word'));model=session.snapshot().document;
 }else{
  model.slides[0].shapes[0].runs[0].text='Updated text';
  const s=model.slides[0].shapes[2];s.runs.find(r=>r.text==='Second paragraph').text='New paragraph';model.slides[0].shapes[3].table.cells[0][0]='One\nNew two';
  const session=new DocumentSession(model,{saved:true});let serial=0;session.execute(replaceShapeText(session.snapshot(),model.slides[0].id,s.id,2,8,'X',()=> 'interop-cross-slide-'+(++serial)));model=session.snapshot().document;
 }
 const out=prepareCompatibleOfficeSave(ext,new TextEncoder().encode(JSON.stringify({mode:'source-overlay',documentId:id,document:model})),id,bytes);
 await writeFile(join(dir,'overlay-edited.'+ext),out);assert.deepEqual(await readFile(path),bytes);
 const after=await inspectForEditor(out,'overlay-edited.'+ext,id);assert.ok(after.sourceOverlay||!after.report.readOnly);console.log('Source overlay '+ext+' edit and reopened source profile passed');
}
