import {verifyM46Print} from './m46-print-check.mjs';
import {verifyM34DynamicArrays,verifySavedM34DynamicArrays} from './m34-dynamic-array-check.mjs';
import {verifyM32FunctionArguments,verifySavedM32FunctionArguments} from './m32-function-arguments-check.mjs';
import {verifyM31Formulas,verifySavedM31Formulas} from './smoke-m31-formulas.mjs';
import {verifyM26Writer,verifyM27Sheets,verifyM28Slides,verifySavedM27Sheets,verifySavedM28Slides} from './m26-m29-interaction-check.mjs';
import {verifyM25Sheets,verifyM25Slides,verifySavedM25Sheets,verifySavedM25Slides} from './m25-fill-visibility-check.mjs';
import {verifyM21Writer,verifyM22Sheets,verifyM23Slides,verifySavedM22Sheets} from './m21-m24-interaction-check.mjs';
import {verifyM20Writer,verifyM20Sheets,verifyM20Slides,verifySavedM20Sheets} from './m20-office-essentials-check.mjs';
import {verifyM17Sheets,verifyM18Slides,verifyM19Ribbon,verifySavedM17Sheets,verifySavedM18Slides} from './m17-m19-check.mjs';
import {verifyWriterM16Basics} from './writer-m16-basics-check.mjs';
import {verifyM11Statistics,verifyM12Slides,verifyCommandSearch} from './m11-m13-check.mjs';
import {verifyWriterM10Completion} from './writer-m10-completion-check.mjs';
import {verifyWriterEverydayFormatting} from './writer-format-check.mjs';
import {verifyWriterFind,verifySlidesFind} from './document-find-check.mjs';
import {verifySheetsDataOperations} from './sheets-data-check.mjs';
import {verifySheetsFindReplace} from './sheets-find-check.mjs';
import {verifySheetsScrollHeaders} from './sheets-scroll-check.mjs';
// SPDX-License-Identifier: MIT
/** Real simultaneous sandboxed processes and per-app singleton/profile checks. */
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,mkdir,writeFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {spawn} from 'node:child_process';
import {createDocument} from '@office-ex/core';
import {writeSheetsXlsx} from '@office-ex/ooxml';
import {inspectForEditor} from '@office-ex/format-service';
import {editorLaunchers,editorArgument,editorExecutable} from './editor-launchers.mjs';
import electronExecutable from 'electron';
import {verifyNativeMainProcess} from './native-process-evidence.mjs';
import {verifyEditorBranding} from './editor-branding-check.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-independent-')),profile=join(work,'profile');
await mkdir(profile);
const fixture=join(work,'Budget test.xlsx'),model=createDocument('sheets','launcher-fixture');
model.sheets[0].cells['1:1']={value:{kind:'number',value:42}};
await writeFile(fixture,writeSheetsXlsx(model));
const env={...process.env,OFFICE_EX_PROFILE_DIR:profile};delete env.ELECTRON_RUN_AS_NODE;
const headless=process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[],entry=resolve('apps/desktop');
const installed=process.env.OFFICE_EX_NATIVE_ROOT?resolve(process.env.OFFICE_EX_NATIVE_ROOT):undefined;
const apps=new Map();
function launchConfig(editor){
 if(installed){
  const path=editor?editorExecutable(editor,process.platform):process.platform==='darwin'?'EX Office.app/Contents/MacOS/EX Office':process.platform==='win32'?'EX Office.exe':'office-ex';
  return {executablePath:join(installed,...path.split('/')),args:headless};
 }
 return {args:[...headless,entry,...(editor?[editorArgument(editor)]:[])]};
}
async function open(editor){
 const app=await electron.launch({...launchConfig(editor),chromiumSandbox:true,env,timeout:30000});apps.set(editor?.kind??'suite',app);
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]',{timeout:30000});
 if(editor){
  await page.waitForFunction(kind=>document.documentElement.dataset.editorIdentity===kind,editor.kind);
  assert.equal(await page.locator('html').getAttribute('data-window-role'),'document');
  assert.ok((await page.title()).endsWith(' — '+editor.name));
  await page.waitForFunction(brand=>{const img=document.querySelector('#home .brand-icon');return img?.complete&&img.naturalWidth===128&&img.getAttribute('src')==='./'+brand+'.png';},editor.brandKey);
 }else assert.equal(await page.locator('html').getAttribute('data-window-role'),'home');
 const native=await app.evaluate(({app,BrowserWindow})=>{const p=BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences();return {pid:process.pid,execPath:process.execPath,name:app.getName(),profile:app.getPath('userData'),session:app.getPath('sessionData'),sandbox:p.sandbox,contextIsolation:p.contextIsolation,nodeIntegration:p.nodeIntegration,webSecurity:p.webSecurity};});
 await verifyEditorBranding(page,editor,await app.evaluate(({app})=>app.getVersion()));
 assert.equal(native.name,editor?.name??'EX Office');assert.equal(native.profile,editor?join(profile,'editors',editor.kind):profile);
 assert.equal(native.session,native.profile);await verifyNativeMainProcess(native,app.process().pid,launchConfig(editor).executablePath??electronExecutable);assert(native.sandbox&&native.contextIsolation&&!native.nodeIntegration&&native.webSecurity);
 return native;
}
async function secondary(editor,...args){
 const app=apps.get(editor.kind),config=launchConfig(editor);
 const child=spawn(config.executablePath??app.process().spawnfile,[...config.args,...args],{env,stdio:'ignore'});
 await new Promise((ok,bad)=>{const timer=setTimeout(()=>{child.kill();bad(Error('Secondary process did not exit'));},15000);child.once('error',e=>{clearTimeout(timer);bad(e);});child.once('exit',code=>{clearTimeout(timer);code===0?ok():bad(Error('Secondary process exited '+code));});});
}
async function verifyNativeSave(key,format,verify,expected){
 const app=apps.get(key),page=await app.firstWindow(),name='m17-m19-native.'+format,path=join(work,name);
 await app.evaluate(({dialog},filePath)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},path);
 await page.locator('#save').click();await page.waitForFunction(name=>document.title.startsWith(name+' — '),name,{timeout:30000});
 const bytes=await readFile(path),inspection=await inspectForEditor(bytes,name,'m17-m19-native-'+format);
 assert.equal(inspection.report.readOnly,false,inspection.semanticFailure?.detail);
 await verify(inspection.editableSheets??inspection.editableSlides,expected);
 console.log('PASS actual host-owned native save and independent semantic reopen '+format);
}
async function close(key){
 const app=apps.get(key);await app.evaluate(({dialog})=>{dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});});await app.close();apps.delete(key);
}
try{
 const evidence=[await open()];for(const editor of editorLaunchers)evidence.push(await open(editor));
 assert.equal(new Set(evidence.map(e=>e.pid)).size,4);assert.equal(new Set(evidence.map(e=>e.profile)).size,4);
 console.log('PASS four simultaneously running application processes and isolated profiles',JSON.stringify(evidence.map(({pid,name})=>({pid,name}))));
 await verifyWriterM16Basics(await apps.get('writer').firstWindow());console.log('PASS Writer caret typing formats and native superscript/subscript');
 await verifyM20Writer(await apps.get('writer').firstWindow());console.log('PASS M20 Writer text format copy/apply and undo');await verifyM21Writer(await apps.get('writer').firstWindow());console.log('PASS M21 Writer table context and Tab navigation');await verifyM26Writer(await apps.get('writer').firstWindow());console.log('PASS M26 Writer brush and boundary drag');
 await verifyWriterFind(await apps.get('writer').firstWindow());console.log('PASS Writer multi-paragraph search, replace and undo/redo');
 await verifyWriterEverydayFormatting(await apps.get('writer').firstWindow());console.log('PASS Writer change case, formatting, paragraph spacing and word count');
 await verifyWriterM10Completion(await apps.get('writer').firstWindow());console.log('PASS Writer outline, page settings, native highlight and table sizing');
 await verifyCommandSearch(await apps.get('writer').firstWindow(),'writer-word-count','word count');await (await apps.get('writer').firstWindow()).locator('#writer-word-count-close').click();console.log('PASS shared ribbon command search in Writer');
 await verifyM19Ribbon(await apps.get('writer').firstWindow(),{denseTab:'layout',searchTarget:'writer-word-count',searchQuery:'word count',closeSelector:'#writer-word-count-close'});console.log('PASS Writer collapsible compact ribbon');
 await verifySlidesFind(await apps.get('slides').firstWindow());console.log('PASS Slides cross-slide search, replace and undo/redo');
 await verifyM12Slides(await apps.get('slides').firstWindow());console.log('PASS Slides editable layout, command search and native wipe slideshow');
 const m18=await verifyM18Slides(await apps.get('slides').firstWindow());console.log('PASS M18 hidden slides, playback, size and M19 ribbon');await verifyM20Slides(await apps.get('slides').firstWindow());console.log('PASS M20 Slides selection pane');await verifyM23Slides(await apps.get('slides').firstWindow());console.log('PASS M23 Slides locks, snap controls and context menu');const m25Slides=await verifyM25Slides(await apps.get('slides').firstWindow());console.log('PASS M25 Slides object hide/show and undo');await verifyM28Slides(await apps.get('slides').firstWindow());console.log('PASS M28 Slides name and layer drag');await verifyNativeSave('slides','pptx',(d,e)=>{verifySavedM18Slides(d,e);verifySavedM25Slides(d,m25Slides);verifySavedM28Slides(d);},m18);
 const sheets=apps.get('sheets'),sheetEditor=editorLaunchers.find(e=>e.kind==='sheets');
 await verifySheetsScrollHeaders(await sheets.firstWindow());console.log('PASS Sheets fixed headers before and after scroll repaint');
 await verifySheetsFindReplace(await sheets.firstWindow());console.log('PASS Sheets workbook search, cross-sheet replace and atomic undo/redo');
 await verifySheetsDataOperations(await sheets.firstWindow());console.log('PASS Sheets row sorting, filtering, visible copy/find and undo/redo');
 await verifyM11Statistics(await sheets.firstWindow());console.log('PASS Sheets visible selection statistics and command search');
 const m17=await verifyM17Sheets(await sheets.firstWindow());console.log('PASS M17 series, paste special, duplicate and M19 keyboard ribbon');await verifyM20Sheets(await sheets.firstWindow());console.log('PASS M20 Sheets AutoSum preview/commit/cancel and undo');await verifyM22Sheets(await sheets.firstWindow());console.log('PASS M22 Sheets drag fill and context menu');await verifyM25Sheets(await sheets.firstWindow());console.log('PASS M25 Sheets reverse fill and overwrite confirm/cancel');const m27=await verifyM27Sheets(await sheets.firstWindow());console.log('PASS M27 Sheets dimension hide/unhide and autoscroll fill; M29 quick menu');await verifyM31Formulas(await sheets.firstWindow());console.log('PASS M31 formulas and native formula assistance');await verifyM32FunctionArguments(await sheets.firstWindow());console.log('PASS M32 complete function argument wizard, range selection and previews');await verifyM34DynamicArrays(await sheets.firstWindow());console.log('PASS M34–M45/M47–M48 native arrays, LAMBDA helpers and expanded function library/wizard and Name Manager, formula auditing, data validation, advanced conditional formatting, native pivot tables, advanced charts, workbook/worksheet protection, advanced data tools and M47–M48 function expansion');await verifyNativeSave('sheets','xlsx',async(d,e)=>{await verifySavedM17Sheets(d,e);verifySavedM20Sheets(d);verifySavedM22Sheets(d);verifySavedM25Sheets(d);verifySavedM27Sheets(d,m27);verifySavedM31Formulas(d);verifySavedM32FunctionArguments(d);verifySavedM34DynamicArrays(d);},m17);
 const opening=sheets.waitForEvent('window',{timeout:30000});await secondary(sheetEditor,fixture);
 const page=await opening;await page.waitForFunction(()=>document.querySelector('[data-address=A1]')?.textContent==='42');
 assert.equal(await page.title(),'Budget test.xlsx — EX XLS');
 const count=sheets.windows().length;await secondary(sheetEditor,fixture);await new Promise(r=>setTimeout(r,500));assert.equal(sheets.windows().length,count);
 console.log('PASS same-editor second launch and duplicate file handling');
 await verifyM46Print(page,sheets,join(work,'m46-print.pdf'));console.log('PASS M46 actual page setup, repeating titles, manual pagination preview and native PDF export');
 if(installed){
  const suite=await apps.get('suite').firstWindow(),opening=sheets.waitForEvent('window',{timeout:30000});
  await suite.locator('#new-xlsx').click();const created=await opening;
  await created.waitForSelector('#sheets-scroll [role=gridcell]');
  assert.equal(await suite.locator('.tab').count(),0);
  console.log('PASS suite launches the installed standalone Sheets application');
 }
 await close('writer');assert.equal(await sheets.evaluate(({app})=>app.getName()),'EX XLS');assert.equal(await apps.get('slides').evaluate(({app})=>app.getName()),'EX PPT');assert.equal(await apps.get('suite').evaluate(({app})=>app.getName()),'EX Office');
 console.log('PASS independent quit leaves all other application processes alive');
 for(const key of [...apps.keys()])await close(key);
}finally{
 for(const app of apps.values())await app.evaluate(({app})=>app.exit()).catch(()=>{});
 await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});
}
