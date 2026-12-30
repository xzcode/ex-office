import {verifyM52LocalData} from './m52-local-data-check.mjs';
import {verifyM53NumericalStability} from './m53-numerical-stability-check.mjs';
import {verifyM53FinancialStability} from './m53-financial-stability-check.mjs';
import {verifyM53StatisticalStability} from './m53-statistical-stability-check.mjs';
import {verifyM53BoundaryCompatibility} from './m53-boundary-compatibility-check.mjs';
import {verifyM54Workspace} from './m54-workspace-check.mjs';
import {verifyM54Writer} from './m54-writer-check.mjs';
import {verifyM54Sheets} from './m54-sheets-check.mjs';
import {verifyM54Slides} from './m54-slides-check.mjs';
import {verifyM55Workspace} from './m55-workspace-check.mjs';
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
import {verifyM14Pdf} from './m14-pdf-check.mjs';
import {verifyM11Statistics,verifyM12Slides,verifySavedM12Slides,verifyCommandSearch} from './m11-m13-check.mjs';
import {verifyWriterM10Completion} from './writer-m10-completion-check.mjs';
import {verifyWriterEverydayFormatting} from './writer-format-check.mjs';
import {verifyWriterFind,verifySlidesFind} from './document-find-check.mjs';
import {verifySheetsDataOperations} from './sheets-data-check.mjs';
import {verifySheetsFindReplace} from './sheets-find-check.mjs';
import {verifySheetsScrollHeaders} from './sheets-scroll-check.mjs';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {revealControl} from './ribbon-test-controls.mjs';
// SPDX-License-Identifier: MIT
/** Verify and launch a locally generated trusted development-preview archive.
 * No arbitrary downloaded archives, no disabled sandbox, no actual user data. */
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {createReadStream} from 'node:fs';
import {mkdir,mkdtemp,readFile,readdir,lstat,readlink,rm,writeFile} from 'node:fs/promises';
import {basename,dirname,isAbsolute,join,relative,resolve,sep} from 'node:path';
import {tmpdir} from 'node:os';
import {execFileSync} from 'node:child_process';
import {_electron as electron} from 'playwright-core';
import {inspectForEditor} from '@office-ex/format-service';

const manifestPath=resolve(process.argv[2]??'');
assert(process.argv[2]?.endsWith('.manifest.json'),'Pass the generated manifest path');
const manifest=JSON.parse(await readFile(manifestPath,'utf8')),prefix=manifestPath.slice(0,-'.manifest.json'.length);
assert(manifest.schema===1&&manifest.channel==='development-preview'&&manifest.formalRelease===false,'Not a generated preview');
assert(manifest.platform===process.platform&&manifest.arch===process.arch,'Wrong native platform');
assert(/^EX-Office-\d+\.\d+\.\d+-dev\.\d+-[a-z0-9]+-[a-z0-9]+$/.test(basename(prefix)),'Invalid preview name');
assert(manifest.appFolder===basename(prefix),'Unexpected app folder');
const expectedExecutable=process.platform==='darwin'?'EX Office.app/Contents/MacOS/EX Office':process.platform==='win32'?'EX Office.exe':'office-ex';
assert(manifest.executable===expectedExecutable,'Unexpected executable');
const hash=async path=>{const h=createHash('sha256');for await(const b of createReadStream(path))h.update(b);return h.digest('hex');};
const sums=await readFile(prefix+'.SHA256SUMS','utf8'),seen=new Set();
for(const line of sums.trim().split('\n')){
 const match=/^([a-f0-9]{64})  ([A-Za-z0-9. _-]+)$/.exec(line);assert(match,'Invalid SHA256SUMS');const [,digest,name]=match;
 assert(name.startsWith(basename(prefix))&&!seen.has(name),'Unexpected checksum entry');seen.add(name);
 assert.equal(await hash(join(dirname(prefix),name)),digest,'Checksum mismatch: '+name);
}
const archive=prefix+(process.platform==='linux'?'.tar.gz':'.zip');assert(seen.has(basename(archive))&&seen.has(basename(manifestPath)),'Incomplete checksum list');
const work=await mkdtemp(join(tmpdir(),'office-ex-preview-check-')),profile=join(work,'profile'),checks=[],startedAt=new Date().toISOString(),errors=[];let app;
const report={schema:1,scope:'Locally generated archive extraction and actual packaged Electron launch; not installer, publisher signature, physical OS or reference Office acceptance.',sourceRevision:manifest.sourceRevision,sourceClean:manifest.sourceClean,platform:process.platform,arch:process.arch,version:manifest.version,archive:basename(archive),archiveSha256:await hash(archive),checks,startedAt};
const record=name=>{checks.push(name);console.log('PASS '+name);};
const safePath=value=>typeof value==='string'&&value.length>0&&!isAbsolute(value)&&!value.includes('\\')&&value.split('/').every(p=>p&&p!=='.'&&p!=='..');
try{
 const tool=process.platform==='win32'?'tar.exe':'tar',names=execFileSync(tool,['-tf',archive],{encoding:'utf8',maxBuffer:8*1024*1024}).split(/\r?\n/).filter(Boolean);
 for(const raw of names){const name=raw.replace(/\/$/,'');assert(safePath(name),'Unsafe archive path');assert(name===manifest.appFolder||name.startsWith(manifest.appFolder+'/')||process.platform==='darwin'&&(name==='__MACOSX'||name.startsWith('__MACOSX/')),'Unexpected archive root');}
 if(process.platform==='darwin')execFileSync('ditto',['-x','-k',archive,work],{stdio:'inherit'});
 else execFileSync(tool,['-xf',archive,'-C',work],{stdio:'inherit'});
 const folder=join(work,manifest.appFolder);
 // Each file or link is compared to the independently computed staging manifest.
 const actual=[];
 async function visit(dir){for(const name of (await readdir(dir)).sort()){
  const path=join(dir,name),info=await lstat(path),rel=relative(folder,path).split(sep).join('/');
  if(info.isDirectory())await visit(path);
  else if(info.isSymbolicLink()){const target=await readlink(path),resolved=resolve(dirname(path),target);assert(!isAbsolute(target)&&(resolved===folder||resolved.startsWith(folder+sep)),'Unsafe package symlink');actual.push({path:rel,symlink:target});}
  else{assert(info.isFile(),'Unexpected special file');actual.push({path:rel,bytes:info.size,sha256:await hash(path)});}
 }}
 await visit(folder);assert.deepEqual(actual,manifest.files,'Extracted file tree mismatch');record('Archive checksum and every packaged file/link verified');
 const appDir=process.platform==='darwin'?join(folder,'EX Office.app','Contents','Resources','app'):join(folder,'resources','app');
 const appPackage=JSON.parse(await readFile(join(appDir,'package.json'),'utf8'));assert.equal(appPackage.version,manifest.version);
 assert.equal(appPackage.main,'dist/desktop/main.cjs');assert.ok(actual.some(f=>f.path.endsWith('/dist/licenses/THIRD_PARTY_NOTICES.md')));
 await prepareTabbedProfile(profile);
 if(process.platform==='linux'&&process.env.OFFICE_EX_CONFIGURE_TEST_SANDBOX==='1'){
  // CI-only setup in the freshly extracted private directory. No privilege
  // changes to user files or distributed archives.
  execFileSync('sudo',['chown','root:root',join(folder,'chrome-sandbox')],{stdio:'inherit'});
  execFileSync('sudo',['chmod','4755',join(folder,'chrome-sandbox')],{stdio:'inherit'});
 }
 const env={...process.env,OFFICE_EX_PROFILE_DIR:profile};delete env.ELECTRON_RUN_AS_NODE;
 const start=performance.now();
 app=await electron.launch({executablePath:join(folder,manifest.executable),chromiumSandbox:true,args:process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[],env,timeout:30000});
 const page=await app.firstWindow();page.on('pageerror',e=>errors.push(String(e)));await page.waitForSelector('body[data-ready=true]',{timeout:30000});
 report.startupMs=performance.now()-start;
 report.runtime=await app.evaluate(({app,BrowserWindow})=>{const w=BrowserWindow.getAllWindows()[0],p=w.webContents.getLastWebPreferences();return {packaged:app.isPackaged,name:app.getName(),version:app.getVersion(),electron:process.versions.electron,chromium:process.versions.chrome,sandbox:p.sandbox,contextIsolation:p.contextIsolation,nodeIntegration:p.nodeIntegration,webSecurity:p.webSecurity,devToolsOpened:(w.webContents.openDevTools({mode:'detach'}),w.webContents.isDevToolsOpened()),noSandbox:app.commandLine.hasSwitch('no-sandbox')||app.commandLine.hasSwitch('disable-setuid-sandbox')};});
 assert.deepEqual(report.runtime,{...report.runtime,packaged:true,name:'EX Office',version:manifest.version,electron:manifest.electron,sandbox:true,contextIsolation:true,nodeIntegration:false,webSecurity:true,devToolsOpened:false,noSandbox:false});
 assert.deepEqual(await page.evaluate(()=>[typeof window.require,typeof window.process]),['undefined','undefined']);record('Actual packaged executable launches with sandbox, restricted preload and disabled DevTools');
 const brandingPath=join(appDir,'dist','desktop','branding','manifest.json'),branding=JSON.parse(await readFile(brandingPath,'utf8'));
 assert.equal(manifest.branding.sha256,await hash(brandingPath));assert.ok(branding.files.some(f=>f.name==='office-ex.ico')&&branding.files.some(f=>f.name==='office-ex.icns'));
 for(const item of branding.files)assert.equal(await hash(join(appDir,'dist','desktop','branding',item.name)),item.sha256,item.name);
 await page.waitForFunction(()=>{const icon=document.querySelector('.brand-icon');return icon instanceof HTMLImageElement&&icon.complete&&icon.naturalWidth===128;});
 assert.equal(await page.locator('#product-version').textContent(),manifest.version);
 assert.equal(await page.locator('#footer-version').textContent(),'EX Office · '+manifest.version);
 await page.locator('#about').click();await page.waitForSelector('#about-dialog[open]');
 assert.equal(await page.locator('#about-version').textContent(),manifest.version);
 await page.locator('#about-dialog button[value=close]').click();
 assert.equal(await page.locator('.product-card').count(),3);assert.equal(await page.locator('.internal-drafts').evaluate(el=>el.open),false);
 if(process.platform==='darwin')assert.equal(await hash(join(folder,'EX Office.app','Contents','Resources','office-ex.icns')),await hash(join(appDir,'dist','desktop','branding','office-ex.icns')));
 if(process.platform==='darwin'){
  const nativeTitlebar=await app.evaluate(({BrowserWindow})=>{const w=BrowserWindow.getAllWindows()[0];return {buttons:w.getWindowButtonPosition(),window:w.getBounds(),content:w.getContentBounds()};});
  assert.ok(nativeTitlebar.buttons&&nativeTitlebar.buttons.x>=8&&nativeTitlebar.buttons.x<=26&&nativeTitlebar.buttons.y>=8&&nativeTitlebar.buttons.y<=28);
  assert.ok(Math.abs(nativeTitlebar.window.height-nativeTitlebar.content.height)<=2,'The web header must occupy the native titlebar space');
  const header=await page.evaluate(()=>{const bar=document.querySelector('#office-titlebar'),brand=document.querySelector('#home');return {platform:document.documentElement.dataset.platform,top:bar.getBoundingClientRect().top,left:brand.getBoundingClientRect().left,padding:getComputedStyle(bar).paddingLeft,buttonRegion:getComputedStyle(brand).getPropertyValue('-webkit-app-region')||getComputedStyle(brand).getPropertyValue('app-region')};});
  assert.equal(header.platform,'darwin');assert.equal(header.top,0);assert.ok(header.left>=88&&parseFloat(header.padding)>=88);assert.equal(header.buttonRegion,'no-drag');
  report.nativeTitlebar={...nativeTitlebar,header};
 }
 record('Product branding, native icon assets, real version, About and native-format home verified');

 await page.locator('#settings').click();await page.locator('#language').selectOption('en-US');await page.locator('#document-language').selectOption('en-US');await page.locator('#settings-dialog button[value=close]').click();
 for(const format of ['doc','docx','xls','xlsx','ppt','pptx']){
  let m12Layout,m17Sheets,m18Slides,m25Slides,m27Sheets;
  console.log('CHECK '+format);const name='preview-check.'+format,path=join(work,name);await (await revealControl(page,'#new-'+format)).click();
  await page.waitForSelector('.tab[aria-selected=true]');
  if(format==='xlsx'){await verifySheetsScrollHeaders(page);record('Sheets headers stay fixed before and after scroll repaint');await verifySheetsFindReplace(page);record('Sheets workbook search, cross-sheet replace and atomic undo/redo');await verifySheetsDataOperations(page);record('Sheets row sorting, filtering, visible copy/find and undo/redo');await verifyM11Statistics(page);record('Sheets visible selection statistics and command search');m17Sheets=await verifyM17Sheets(page);record('M17 series, paste special, duplicate worksheet and M19 ribbon');await verifyM20Sheets(page);record('M20 Sheets AutoSum preview/commit/cancel and undo');await verifyM22Sheets(page);record('M22 Sheets drag fill and context menu');await verifyM25Sheets(page);record('M25 Sheets reverse fill and overwrite confirm/cancel');m27Sheets=await verifyM27Sheets(page);record('M27 Sheets dimension hide/unhide and autoscroll fill; M29 quick menu');await verifyM31Formulas(page);record('M31 formula completion, reference toggle, function library and new calculations');await verifyM32FunctionArguments(page);record('M32 function argument wizard, range selection and isolated previews');await verifyM34DynamicArrays(page);record('M34–M45/M47–M48 dynamic arrays, higher-order LAMBDA and financial/statistical/engineering/date functions and Name Manager, formula auditing, data validation, advanced conditional formatting, native pivot tables, advanced charts, workbook/worksheet protection, advanced data tools and M47–M48 function expansion');}
  if(format==='docx'){await verifyWriterM16Basics(page);record('Writer caret typing formats and native superscript/subscript');await verifyM20Writer(page);record('M20 Writer text format copy/apply and undo');await verifyM21Writer(page);record('M21 Writer table context and Tab navigation');await verifyM26Writer(page);record('M26 Writer brush and boundary drag');await verifyWriterFind(page);record('Writer multi-paragraph search, replace and undo/redo');await verifyWriterEverydayFormatting(page);record('Writer change case, formatting, paragraph spacing and word count');await verifyWriterM10Completion(page);record('Writer outline, page settings, native highlight and table sizing');await verifyCommandSearch(page,'writer-word-count','word count');await page.locator('#writer-word-count-close').click();record('Writer shared ribbon command search');await verifyM19Ribbon(page,{denseTab:'layout',searchTarget:'writer-word-count',searchQuery:'word count',closeSelector:'#writer-word-count-close'});record('M19 Writer compact collapsible ribbon');}
  else if(format==='pptx'){await verifySlidesFind(page);record('Slides cross-slide search, replace and undo/redo');m12Layout=await verifyM12Slides(page);record('Slides editable layout and native wipe slideshow');m18Slides=await verifyM18Slides(page);record('M18 hidden slides, playback, size and M19 ribbon');await verifyM20Slides(page);record('M20 Slides selection pane');await verifyM23Slides(page);record('M23 Slides locks, snap controls and context menu');m25Slides=await verifyM25Slides(page);record('M25 Slides object hide/show and undo');await verifyM28Slides(page);record('M28 Slides name and layer drag');}
  else if(format==='ppt'){await (await revealControl(page,'#slide-insert-text')).click();await (await revealControl(page,'#slide-text-editor')).fill('Packaged Slides test');}
  await app.evaluate(({dialog},filePath)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath});dialog.showOpenDialog=async()=>({canceled:false,filePaths:[filePath]});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},path);
  await page.locator('#save').click();try{await page.waitForFunction(name=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent===name,name,{timeout:30000});}catch(error){const ui=await page.evaluate(()=>({title:document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent,status:document.querySelector('#document-status')?.textContent,notice:document.querySelector('#message')?.textContent,save:document.querySelector('#save')?.disabled}));throw new Error(format+' save: '+JSON.stringify(ui)+'; '+error);}
  const bytes=await readFile(path),inspection=await inspectForEditor(bytes,name,'package-check-'+format);assert.equal(inspection.report.readOnly,false,format);
  assert.equal(inspection.editableWriterFormat??inspection.editableSheetsFormat??inspection.editableSlidesFormat,format);
  if(format==='pptx'){
   verifySavedM12Slides(inspection.editableSlides,m12Layout);verifySavedM18Slides(inspection.editableSlides,m18Slides);verifySavedM25Slides(inspection.editableSlides,m25Slides);verifySavedM28Slides(inspection.editableSlides);
   record('Native slide layout and transitions survive save/reopen');
  }
  if(format==='xlsx'){
   await verifySavedM17Sheets(inspection.editableSheets,m17Sheets);verifySavedM20Sheets(inspection.editableSheets);verifySavedM22Sheets(inspection.editableSheets);verifySavedM25Sheets(inspection.editableSheets);verifySavedM27Sheets(inspection.editableSheets,m27Sheets);verifySavedM31Formulas(inspection.editableSheets);verifySavedM32FunctionArguments(inspection.editableSheets);verifySavedM34DynamicArrays(inspection.editableSheets);
   const sheet=inspection.editableSheets.sheets.find(s=>s.tables?.length);
   assert.ok(sheet?.autoFilter?.tableId&&sheet.tables.some(t=>t.id===sheet.autoFilter.tableId),'Native table and active filter must survive save');
   assert.equal(sheet.autoFilter.criteria[0].value,'East');
   record('Native Excel table and filter persist through save and reopen');
  }
  await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(()=>document.querySelectorAll('.tab').length===0);
  await page.locator('#open').click();await page.waitForFunction(name=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent===name,name);
  await page.waitForFunction(()=>document.querySelector('#save')&&!document.querySelector('#save').disabled);
  await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(()=>document.querySelectorAll('.tab').length===0);
  record('Packaged create, native save, parse and reopen '+format.toUpperCase());
 }
 await verifyM52LocalData(page,app,work);record('M52 local CUBE source edits and authorized RTD file refresh/disconnect/native save verified');
 await verifyM53NumericalStability(page,app,work);record('M53 stable sum, large-offset variance, dependent recalc and native cache verified');
 await verifyM53FinancialStability(page,app,work);record('M53 bracketed financial rates, stable annuities, cash-flow recalc and native cache verified');
 await verifyM53StatisticalStability(page,app,work);record('M53 tail quantiles, exact binomial jumps and centered regression spill/native cache verified');
 await verifyM53BoundaryCompatibility(page,app,work);record('M53 complete date/clock text, decimal boundaries, long wildcard search and native cache verified');
 await verifyM54Workspace(page,app,work);record('M54 native three-editor viewport, ribbon paging, stable tab navigation, command focus, RTL dark and workbook save verified');
 await verifyM54Writer(page,app,work);record('M54 Doc style gallery, mixed formatting, page and outline navigation, native save verified');
 await verifyM54Sheets(page,app,work);record('M54 Xls formula drafts, multiline editing, worksheet navigation and native save verified');
 await verifyM54Slides(page,app,work);record('M54 PPT page keyboard and context commands, responsive previews, zoom and native save verified');
 await verifyM55Workspace(page,app,work);record('M55 background open, duplicate document, preserved draft and bounded workspace resources verified');
 await verifyM14Pdf(page,app,work);record('Deferred local PDF engine and isolated native export verified');
 await page.locator('#new-xlsx').click();await page.waitForSelector('#sheets-scroll [role=gridcell]');
 const sheetsPdf=join(work,'m46-native.pdf');await verifyM46Print(page,app,sheetsPdf);
 await page.waitForFunction(()=>!document.querySelector('#export-pdf')?.disabled);
 await app.evaluate(({dialog},file)=>{dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});dialog.showOpenDialog=async()=>({canceled:false,filePaths:[file]});},sheetsPdf);
 await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(()=>!document.querySelector('.tab[aria-selected=true]'));
 await page.locator('#open').click();await page.waitForSelector('#pdf-workspace[data-loaded=true]',{timeout:30000});
 assert.equal(await page.locator('#pdf-workspace').getAttribute('data-pages'),'2');
 await page.locator('#pdf-search').fill('Record 4');await page.locator('#pdf-find').click();await page.waitForSelector('.pdf-match-current',{timeout:30000});
 assert.equal(await page.locator('#pdf-workspace').getAttribute('data-page'),'2');
 await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(()=>!document.querySelector('.tab[aria-selected=true]'));
 record('M46 page setup, repeating title, manual break and two-page native Sheets PDF export/reopen verified');

 const blocked=await page.evaluate(async()=>{try{await fetch('https://example.invalid/office-ex-preview-check');return false;}catch{return true;}});
 assert.equal(blocked,true);assert.deepEqual(errors,[]);record('Packaged renderer blocks external requests and reports no page errors');
 let timer;try{await Promise.race([app.close(),new Promise((_,reject)=>{timer=setTimeout(()=>reject(Error('Packaged Quit timeout')),20000);})]);}finally{clearTimeout(timer);}app=undefined;
 record('Packaged app exits normally');report.completedAt=new Date().toISOString();
}catch(error){report.failure=String(error);if(app){const child=app.process();const exited=new Promise(resolve=>child.once('exit',resolve));await app.evaluate(({app})=>app.exit(1)).catch(()=>{});if(child.exitCode===null)await Promise.race([exited,new Promise(resolve=>setTimeout(resolve,3000))]);}throw error;}
finally{await writeFile(prefix+'.verification.json',JSON.stringify(report,null,2)+'\n');await rm(work,{recursive:true,force:true,maxRetries:8,retryDelay:200});}
console.log(JSON.stringify(report,null,2));
