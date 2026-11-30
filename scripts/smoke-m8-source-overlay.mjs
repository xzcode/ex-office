// SPDX-License-Identifier: MIT
/** Actual sandboxed native workspaces and source-preserving save boundary. */
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {revealControl} from './ribbon-test-controls.mjs';
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,copyFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {recoverEditableOffice,openOpc,openSheetsXlsx,parseXml,childElements} from '@office-ex/ooxml';
const fixtures=resolve(process.argv[2]),work=await mkdtemp(join(tmpdir(),'oex-source-overlay-')),profile=join(work,'profile');
await prepareTabbedProfile(profile);
let app;
async function wait(fn,label,timeout=30000){const end=Date.now()+timeout;let last;while(Date.now()<end){try{if(await fn())return;}catch(e){last=String(e);}await new Promise(r=>setTimeout(r,150));}throw Error('Timed out '+label+(last?': '+last:''));}
try{
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow(),errors=[];page.on('pageerror',e=>errors.push(String(e)));await page.waitForSelector('body[data-ready=true]');
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.ok(prefs.sandbox&&prefs.contextIsolation&&!prefs.nodeIntegration&&prefs.webSecurity);
 await page.locator('#settings').click();await page.locator('#language').selectOption('en-US');await page.locator('#settings-dialog button[value=close]').click();
 const open=async(file,selector)=>{await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);await page.locator('#open').click();await page.waitForSelector(selector,{timeout:45000});await page.waitForSelector('#source-overlay-banner');};
 const close=async()=>{await page.locator('.tab[aria-selected=true] .tab-close').click();await wait(async()=>await page.locator('.tab').count()===0,'close');};
 const choose=async(path)=>app.evaluate(({dialog},p)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath:p});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},path);
 for(const [ext,selector,exceptions]of [['xlsx','#sheets-scroll',['xl/worksheets/sheet1.xml','xl/worksheets/sheet2.xml','xl/worksheets/sheet3.xml','xl/sharedStrings.xml','xl/styles.xml']],['docx','#writer-native-workspace,.writer-native-workspace',['word/document.xml']],['pptx','#slide-canvas',['ppt/slides/slide1.xml']]]){
  const src=join(work,'source.'+ext),target=join(work,'preserved.'+ext);await copyFile(join(fixtures,'overlay.'+ext),src);
  const baseline=await readFile(src),parts=openOpc(baseline).parts;
  const sameParts=async(path)=>{const after=openOpc(await readFile(path)).parts;assert.equal(after.size,parts.size);for(const [n,b]of parts)if(!exceptions.includes(n))assert.deepEqual(after.get(n),b,n);};
  const value=async(path)=>{const model=recoverEditableOffice(await readFile(path),'smoke','Synthetic').document;return model.kind==='sheets'?model.sheets[0].cells['1:1'].value.value:model.kind==='writer'?model.sections[0].blocks[0].runs.map(r=>r.text).join(''):model.slides[0].shapes[0].runs.map(r=>r.text).join('');};
  const edit=async(v)=>{
   if(ext==='xlsx'){await page.locator('#sheets-scroll [data-address=A1]').click();const input=page.locator('#sheets-formula');await input.fill(v);await input.press('Enter');}
   else if(ext==='docx'){await revealControl(page,'#draft-text');await page.locator('#draft-text').fill(v);await page.locator('#draft-text').press('Tab');}
   else{await page.locator('#slide-canvas [data-shape-id]').first().click();const input=await revealControl(page,'#slide-text-editor');await input.fill(v);await input.press('Tab');}
  };
  await open(src,selector);
  const first='First '+ext;await edit(first);
  if(ext==='xlsx'){
   await (await revealControl(page,'#sheet-bold')).click();
   await (await revealControl(page,'#sheet-italic')).click();
   const fill=await revealControl(page,'#sheet-fill-color');await fill.fill('#165890');await fill.dispatchEvent('change');
  }
  await page.locator('#save').click();await wait(async()=>await value(src)===first,'first original save '+ext);await sameParts(src);
  if(ext==='xlsx'){
   const m=recoverEditableOffice(await readFile(src),'smoke','Synthetic').document;
   assert.equal(m.sheets[0].cells['1:1'].style.bold,true);assert.equal(m.sheets[0].cells['1:1'].style.italic,true);
   assert.equal(m.sheets[0].cells['1:1'].style.fill.blue,144);assert.equal(!!m.sheets[0].cells['1:2'].style?.bold,false);
  }
  if(ext==='xlsx'){
   // Edit an actual numeric dependency using the normal workspace and
   // verify formula caches across three original worksheet parts.
   const input=page.locator('#sheets-formula');
   await page.locator('#sheets-scroll [data-address=C2]').click();await input.fill('50');await input.press('Enter');
   await page.locator('#save').click();
   const cache=async(path,sheet,address)=>{
    const pkg=openOpc(await readFile(path)),root=parseXml(pkg.parts.get('xl/worksheets/sheet'+sheet+'.xml')).documentElement;
    const data=childElements(root).find(e=>e.localName==='sheetData'),cell=childElements(data).flatMap(row=>childElements(row)).find(c=>c.getAttribute('r')===address);
    return childElements(cell).find(c=>c.localName==='v')?.textContent;
   };
   await wait(async()=>await cache(src,1,'D2')==='100'&&await cache(src,1,'E2')==='OK'&&await cache(src,2,'C2')==='101'&&await cache(src,3,'C2')==='102','cross-sheet formula cache save');
   await sameParts(src);
  }
  const second='Second '+ext;await edit(second);await page.locator('#save').click();await wait(async()=>await value(src)===second,'second original save '+ext);await sameParts(src);
  const saved=await readFile(src);await choose(target);await page.locator('#save-as').click();await wait(async()=>await value(target)===second,'preserved Save As '+ext);await sameParts(target);assert.deepEqual(await readFile(src),saved);
  await close();await open(target,selector);assert.equal(await value(target),second);
  if(ext==='xlsx')assert.equal(await (await revealControl(page,'#sheet-bold')).getAttribute('aria-pressed'),'true');
  await close();
  console.log('PASS '+ext+' normal editor original save, second save, preserved Save As, reopen and unchanged package parts');
 }
 assert.deepEqual(errors,[]);await app.close();app=undefined;
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
