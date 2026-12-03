// SPDX-License-Identifier: MIT
/** Real sandboxed cold start, second-process entry, duplicate protection
 * and the same user profile without the suite home appearing. */
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,mkdir,writeFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {spawn} from 'node:child_process';
import {createDocument} from '@office-ex/core';
import {writeSheetsXlsx} from '@office-ex/ooxml';
import {editorLaunchers,editorArgument} from './editor-launchers.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-launchers-')),profile=join(work,'profile');
await mkdir(profile);
const fixture=join(work,'Budget test.xlsx'),model=createDocument('sheets','launcher-fixture');
model.sheets[0].cells['1:1']={value:{kind:'number',value:42}};
await writeFile(fixture,writeSheetsXlsx(model));
const env={...process.env,OFFICE_EX_PROFILE_DIR:profile};delete env.ELECTRON_RUN_AS_NODE;
const headless=process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[],entry=resolve('apps/desktop');
let app;
async function wait(fn,label){const end=Date.now()+30000;while(Date.now()<end){try{const v=await fn();if(v)return v;}catch{}await new Promise(r=>setTimeout(r,100));}throw Error('Timed out '+label);}
async function openEditor(kind){
 const editor=editorLaunchers.find(e=>e.kind===kind);
 return wait(async()=>{for(const page of app.windows())if(!page.isClosed()&&await page.locator('body[data-ready=true]').count()&&(await page.locator('html').getAttribute('data-editor-identity'))===kind&&await page.locator('#home .brand-icon[src="./'+editor.brandKey+'.png"]').evaluate(e=>e.complete&&e.naturalWidth===128)&&(await page.title()).endsWith(' — '+editor.name))return page;},kind+' editor');
}
async function invoke(...args){
 const child=spawn(app.process().spawnfile,[...headless,entry,...args],{env,stdio:'ignore'});
 await new Promise((ok,bad)=>{child.once('error',bad);child.once('exit',code=>code===0?ok():bad(Error('Secondary launcher exited '+code)));});
}
try{
 app=await electron.launch({chromiumSandbox:true,args:[...headless,entry,'--ex-editor=writer'],env,timeout:30000});
 const writer=await openEditor('writer');assert.equal(app.windows().length,1);assert.equal(await writer.locator('html').getAttribute('data-window-role'),'document');
 assert.equal(await writer.locator('#home .brand-icon').isVisible(),true);
 console.log('PASS Writer cold start opens a native document window without suite home');
 for(const kind of ['sheets','slides']){await invoke('--ex-editor='+kind);const page=await openEditor(kind);assert.equal(await page.locator('html').getAttribute('data-window-role'),'document');}
 assert.equal(app.windows().filter(p=>!p.isClosed()).length,3);
 console.log('PASS Sheets and Slides independent entry in the shared instance');
 await invoke('--ex-editor=writer',fixture);
 const opened=await wait(async()=>{for(const p of app.windows())if(!p.isClosed()&&(await p.title())==='Budget test.xlsx — EX Sheets'&&await p.locator('body[data-ready=true]').count())return p;},'actual format routing');
 assert.equal(await opened.locator('[data-address=A1]').textContent(),'42');assert.equal(app.windows().filter(p=>!p.isClosed()).length,4);
 await invoke('--ex-editor=sheets',fixture);await new Promise(r=>setTimeout(r,400));
 assert.equal(app.windows().filter(p=>!p.isClosed()).length,4);
 const runtime=await app.evaluate(({app,BrowserWindow})=>({name:app.getName(),profile:app.getPath('userData'),windows:BrowserWindow.getAllWindows().map(w=>{const p=w.webContents.getLastWebPreferences();return {sandbox:p.sandbox,contextIsolation:p.contextIsolation,nodeIntegration:p.nodeIntegration,webSecurity:p.webSecurity};})}));
 assert.equal(runtime.name,'EX Office');assert.equal(runtime.profile,profile);assert.ok(runtime.windows.every(p=>p.sandbox&&p.contextIsolation&&!p.nodeIntegration&&p.webSecurity));
 console.log('PASS Actual file type determines editor; duplicate source opens reuse the authorized window');
 await app.evaluate(({dialog})=>{dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});});
 await app.close();app=undefined;
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
