// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {writeFile,readFile,mkdir} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {writeWriterDocx,openSheetsXlsx} from '@office-ex/ooxml';

/** Observe actual native observers/workers. Held messages contain the real
 * format worker result: only delivery order is controlled, never the model. */
export async function verifyM55Workspace(page,app,work,captureDir){
 assert.equal(await page.locator('#tablist .tab').count(),0,'lifecycle acceptance starts without documents');
 await page.addInitScript(()=>{
  const observations=new Map(),workers=new Set(),held=[];
  const tracker={holdInspection:false,released:0,held:()=>held.length,release(){for(const deliver of held.splice(0))deliver();},counts(){return {observers:observations.size,targets:[...observations.values()].reduce((n,s)=>n+s.size,0),detached:[...observations.values()].flatMap(s=>[...s]).filter(e=>!e.isConnected).length,workers:workers.size};}};
  for(const name of ['ResizeObserver','IntersectionObserver']){
   const Original=window[name];
   window[name]=class extends Original{
    constructor(callback){super(callback);this.targets=new Set();}
    observe(target,...options){this.targets.add(target);observations.set(this,this.targets);return super.observe(target,...options);}
    unobserve(target){this.targets.delete(target);if(!this.targets.size)observations.delete(this);return super.unobserve(target);}
    disconnect(){this.targets.clear();observations.delete(this);return super.disconnect();}
   };
  }
  const NativeWorker=window.Worker;
  window.Worker=class extends NativeWorker{
   constructor(...args){super(...args);workers.add(this);this.addEventListener('message',event=>{
    const deliver=()=>{this.listener?.call(this,event);tracker.released++;};
    if(this.requestType==='inspect'&&tracker.holdInspection){tracker.holdInspection=false;held.push(deliver);}else deliver();
   });}
   get onmessage(){return this.listener??null;}
   set onmessage(listener){this.listener=listener;}
   postMessage(message,...rest){this.requestType=message?.type;return super.postMessage(message,...rest);}
   terminate(){workers.delete(this);return super.terminate();}
  };
  window.__m55Workspace=tracker;
 });
 await page.reload();await page.waitForSelector('body[data-ready=true]');
 const baseline=await page.evaluate(()=>window.__m55Workspace.counts());
 assert.equal(baseline.detached,0);
 await app.evaluate(({dialog})=>{dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});});
 await page.locator('#home').click();await page.locator('#new-xlsx').click();await page.locator('#sheets-scroll').waitFor();
 const workbookId=await page.locator('#tablist .tab[aria-selected=true]').getAttribute('data-tab-id');
 await page.locator('#sheets-formula').fill('=6*7');await page.locator('#sheets-formula').press('Enter');
 await page.waitForFunction(()=>document.querySelector('[data-address=A1]')?.textContent==='42');
 const activeCalculation=await page.evaluate(()=>window.__m55Workspace.counts());assert.ok(activeCalculation.workers>=1,'actual calculation worker exists before leaving the sheet');
 const source=createDocument('writer','m55-background','Background file');
 source.sections[0].blocks[0].runs=[{type:'text',id:'background-text',text:'A real file parsed in the background.'}];
 const background=join(work,'m55-background.docx');await writeFile(background,writeWriterDocx(source));
 await app.evaluate(({dialog},file)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[file]});},background);
 await page.evaluate(()=>{window.__m55Workspace.holdInspection=true;});
 await page.locator('#open').click();
 await page.waitForFunction(()=>window.__m55Workspace.held()===1&&document.querySelectorAll('#tablist .tab[aria-busy=true]').length===1);
 assert.equal(await page.evaluate(()=>window.__m55Workspace.counts().workers),1,'leaving the workbook terminates its worker; only held file inspection remains');
 const backgroundId=await page.locator('#tablist .tab[aria-busy=true]').getAttribute('data-tab-id');
 await page.locator('#tablist .tab[data-tab-id="'+workbookId+'"]').click();await page.locator('#sheets-scroll').waitFor();
 const original=await page.locator('#sheets-scroll').elementHandle();
 await page.locator('#sheets-formula').fill('=99+1');
 await page.evaluate(()=>window.__m55Workspace.release());
 await page.locator('#tablist .tab[data-tab-id="'+backgroundId+'"][aria-busy=false]').waitFor();
 assert.equal(await original.evaluate(el=>el.isConnected),true,'background parsing must not remount the editor being used');
 assert.equal(await page.locator('#sheets-formula').inputValue(),'=99+1','background completion retains the uncommitted draft');
 assert.equal(await page.locator('[data-address=A1]').textContent(),'42');
 assert.equal(await page.locator('#tablist .tab[aria-selected=true]').getAttribute('data-tab-id'),workbookId);
 await page.locator('#sheets-formula-cancel').click();assert.equal(await page.locator('#sheets-formula').inputValue(),'=6*7');
 const file=join(work,'m55-lifecycle.xlsx');
 await app.evaluate(({dialog},filePath)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath});dialog.showOpenDialog=async()=>({canceled:false,filePaths:[filePath]});},file);
 await page.locator('#save').click();
 await page.waitForFunction(()=>document.querySelector('#tablist .tab[aria-selected=true] .tab-title')?.textContent==='m55-lifecycle.xlsx'&&!document.querySelector('#save').disabled);
 const saved=openSheetsXlsx(await readFile(file),'m55-lifecycle');assert.equal(saved.document.sheets[0].cells['1:1'].value.source,'=6*7');assert.equal(new Map(saved.cachedValues).get(saved.document.sheets[0].id+'!1:1').value,42);
 const duplicate=await page.locator('#sheets-scroll').elementHandle(),count=await page.locator('#tablist .tab').count();
 await page.locator('#open').click();
 // A native dialog and file-identity lookup cross IPC. Observe several
 // rendering turns after the user action, without inventing a new callback.
 await page.evaluate(async()=>{for(let i=0;i<12;i++)await new Promise(requestAnimationFrame);});
 assert.equal(await page.locator('#tablist .tab').count(),count);assert.equal(await duplicate.evaluate(el=>el.isConnected),true,'opening the active file again preserves its editor');
 await page.locator('#home').click();await page.locator('#new-pptx').click();await page.locator('#slide-canvas').waitFor();
 const slidesId=await page.locator('#tablist .tab[aria-selected=true]').getAttribute('data-tab-id');
 const samples=[];
 for(let run=0;run<6;run++){
  for(const id of [backgroundId,workbookId,slidesId]){
   await page.locator('#tablist .tab[data-tab-id="'+id+'"]').click();
   await page.evaluate(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))));
   const measure=await page.evaluate(()=>window.__m55Workspace.counts());assert.equal(measure.detached,0,'all detached observers released');samples.push(measure);
  }
 }
 for(let kind=0;kind<3;kind++){
  const values=samples.filter((_,index)=>index%3===kind);
  assert.ok(values.every(value=>value.observers<=values[0].observers&&value.targets<=values[0].targets),'observer ownership remains bounded while switching');
 }
 if(captureDir){await mkdir(captureDir,{recursive:true});await writeFile(join(captureDir,'workspace-lifecycle.json'),JSON.stringify({baseline,activeCalculation,samples,checks:['background inspection retains draft','duplicate active open retains DOM','18 document switches release detached observers','saved cancelled draft preserves source']},null,2)+'\n');}
 while(await page.locator('#tablist .tab').count()){
  const n=await page.locator('#tablist .tab').count();await page.locator('#tablist .tab[aria-selected=true] .tab-close').click();await page.waitForFunction(n=>document.querySelectorAll('#tablist .tab').length<n,n);
 }
 await page.waitForFunction(b=>{const c=window.__m55Workspace.counts();return c.detached===0&&c.observers===b.observers&&c.targets===b.targets&&c.workers===0;},baseline);
}
