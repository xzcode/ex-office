// SPDX-License-Identifier: MIT
/** Three actual normal workspaces, copy-only first save, original identity,
 * subsequent native save and native reopen. Independent producer corpus. */
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {revealControl} from './ribbon-test-controls.mjs';
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,copyFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {openSheetsXlsx,openWriterDocx,openSlidesPptx} from '@office-ex/ooxml';
const fixtures=resolve(process.argv[2]),work=await mkdtemp(join(tmpdir(),'oex-editable-copy-')),profile=join(work,'profile');
await prepareTabbedProfile(profile);
let app;
async function wait(fn,label,timeout=30000){const end=Date.now()+timeout;let last;while(Date.now()<end){try{if(await fn())return;}catch(e){last=String(e);}await new Promise(r=>setTimeout(r,150));}throw Error('Timed out '+label+(last?': '+last:''));}
try{
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow(),errors=[];page.on('pageerror',e=>errors.push(String(e)));await page.waitForSelector('body[data-ready=true]');
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.ok(prefs.sandbox&&prefs.contextIsolation&&!prefs.nodeIntegration&&prefs.webSecurity);
 await page.locator('#settings').click();await page.locator('#language').selectOption('en-US');await page.locator('#settings-dialog button[value=close]').click();
 const open=async(file,selector)=>{await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);await page.locator('#open').click();await page.waitForSelector(selector,{timeout:45000});};
 const close=async()=>{await page.locator('.tab[aria-selected=true] .tab-close').click();await wait(async()=>await page.locator('.tab').count()===0,'close');};
 const saveTarget=async(path)=>app.evaluate(({dialog},p)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath:p});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},path);
 for(const [ext,selector]of [['xlsx','#sheets-scroll'],['docx','#writer-native-workspace,.writer-native-workspace'],['pptx','#slide-canvas']]){
  const src=join(work,'source.'+ext),dest=join(work,'edited.'+ext);await copyFile(join(fixtures,'producer.'+ext),src);const original=await readFile(src);
  await open(src,selector);await page.waitForSelector('#editable-copy-banner,#source-overlay-banner');const overlay=await page.locator('#source-overlay-banner').count()>0;
  assert.match(await page.locator('#document-status').textContent(),/Not saved|Unsaved|Editable copy|Preserve original format/i);
  await page.locator('#editable-copy-original').click();await page.waitForSelector('#editable-copy-open');
  await page.locator('#editable-copy-open').click();await page.waitForSelector(overlay?'#source-overlay-banner':'#editable-copy-banner');
  const edit=async(value)=>{
   if(ext==='xlsx'){
    await page.locator('#sheets-scroll [data-address=A1]').click();const input=page.locator('#sheets-formula');await input.fill(value);await input.press('Enter');
   }else if(ext==='docx'){
    await revealControl(page,'#draft-text');await page.locator('#draft-text').fill(value);await page.locator('#draft-text').press('Tab');
   }else{
    const shape=page.locator('#slide-canvas [data-shape-id]').first();await shape.click();const input=await revealControl(page,'#slide-text-editor');await input.fill(value);await input.press('Tab');
   }
  };
  const readValue=async(path)=>{
   const bytes=await readFile(path);
   if(ext==='xlsx')return openSheetsXlsx(bytes,'native').document.sheets[0].cells['1:1'].value.value;
   if(ext==='docx')return openWriterDocx(bytes,'native','Native').document.sections[0].blocks[0].runs.filter(r=>r.type==='text').map(r=>r.text).join('');
   return openSlidesPptx(bytes,'native').document.slides[0].shapes[0].runs.map(r=>r.text).join('');
  };
  const first='Edited '+ext;await edit(first);await wait(async()=>await page.locator('#editable-copy-original').isDisabled(),'dirty recovery guard');
  // A real main-owned save request attempts the original path. Even
  // after explicit overwrite confirmation it must fail.
  await saveTarget(src);await page.locator(overlay?'#source-overlay-copy':'#save').click();await wait(async()=>/Save As requires a different target/i.test((await page.locator('#message').getAttribute('title'))??''),'original path refused');
  assert.deepEqual(await readFile(src),original);assert.ok(await page.locator('#editable-copy-banner,#source-overlay-banner').count());
  await saveTarget(dest);await page.locator(overlay?'#source-overlay-copy':'#save').click();await wait(async()=>await readValue(dest)===first,'first copy save');
  await wait(async()=>await page.locator('#editable-copy-banner,#source-overlay-banner').count()===0,'normal native mode after save');assert.deepEqual(await readFile(src),original);
  const second='Second '+ext;await edit(second);await page.locator('#save').click();await wait(async()=>await readValue(dest)===second,'second native save');
  await close();await open(dest,selector);assert.equal(await page.locator('#editable-copy-banner').count(),0);assert.equal(await readValue(dest),second);assert.deepEqual(await readFile(src),original);await close();
  console.log('PASS '+ext+' normal editable import, source-view choice, original overwrite refused, copy save, second save and native reopen');
 }
 assert.deepEqual(errors,[]);await app.close();app=undefined;
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
