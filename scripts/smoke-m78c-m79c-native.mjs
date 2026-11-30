// SPDX-License-Identifier: MIT
/** Native XLS borders and PPTX rich-paragraph structure, actual sandboxed desktop. */
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {revealControl} from './ribbon-test-controls.mjs';
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,copyFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {openLegacyXls} from '@office-ex/format-service';
import {openSlidesPptx} from '@office-ex/ooxml';
const work=await mkdtemp(join(tmpdir(),'office-ex-m78c-m79c-native-')),profile=join(work,'profile');
await prepareTabbedProfile(profile);
const excel=join(work,'borders.xls'),slides=join(work,'rich-table.pptx');
await copyFile(resolve(process.argv[2]),excel);await copyFile(resolve(process.argv[3]),slides);
let app;
async function until(fn,label){const deadline=Date.now()+30000;while(Date.now()<deadline){try{if(await fn())return;}catch{}await new Promise(r=>setTimeout(r,100));}throw Error('Timed out: '+label);}
try{
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow(),errors=[];page.on('pageerror',e=>errors.push(String(e)));await page.waitForSelector('body[data-ready=true]');
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 await page.locator('#settings').click();await page.locator('#language').selectOption('en-US');await page.locator('#settings-dialog button[value=close]').click();
 const open=async(file,selector)=>{await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);await page.locator('#open').click();await page.waitForSelector(selector);};
 const close=async()=>{await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(()=>document.querySelectorAll('.tab').length===0);};
 await open(excel,'#sheets-scroll');const cell=addr=>page.locator('#sheets-scroll .sheets-cell[data-address="'+addr+'"]');
 const edit=async(address,direction,line,color)=>{
  await cell(address).click();await (await revealControl(page,'#sheet-diagonal-open')).click();await page.waitForSelector('#sheet-diagonal-dialog[open]');
  await page.locator('#sheet-diagonal-direction').selectOption(direction);
  if(direction!=='none'){await page.locator('#sheet-diagonal-line').selectOption(line);await page.locator('#sheet-diagonal-color').fill(color);}
  await page.locator('#sheet-diagonal-apply').click();await page.waitForFunction(()=>!document.querySelector('#sheet-diagonal-dialog[open]'));
 };
 await edit('B1','both','mediumDashDotDot','#165890');await edit('A1','none');
 assert.match(await cell('B1').evaluate(e=>getComputedStyle(e).backgroundImage),/data:image\/svg\+xml/);assert.equal(await cell('A1').evaluate(e=>getComputedStyle(e).backgroundImage),'none');
 await page.locator('#save').click();
 await until(async()=>{const d=openLegacyXls(await readFile(excel),'native').document.sheets[0].cells;return d['1:2'].style?.diagonalBorder?.line==='mediumDashDotDot'&&!d['1:1'].style?.diagonalBorder;},'legacy border save');
 const x=openLegacyXls(await readFile(excel),'native');
 assert.equal(x.document.sheets[0].cells['1:1'].style.borderEdges.bottom.line,'mediumDashDot');assert.equal(x.document.sheets[0].cells['1:2'].style.border.width,9525);
 assert.ok(x.cachedValues.some(([key,v])=>key==='sheet-1!1:2'&&v.kind==='number'&&v.value===91));
 await close();await open(excel,'#sheets-scroll');assert.match(await cell('B1').evaluate(e=>getComputedStyle(e).backgroundImage),/data:image\/svg\+xml/);await close();
 console.log('PASS XLS native diagonal controls, legacy save and reopen with formula caches');
 await open(slides,'.slides-stage .slides-native-table');const mixed=()=>page.locator('.slides-stage .slides-native-table .slides-table-cell[data-row="2"][data-column="3"]');
 await mixed().dblclick();await page.waitForSelector('#slide-table-dialog[open]');
 const input=page.locator('#slide-table-cells textarea[data-row="2"][data-column="3"]');
 await input.fill('Bold\n Tail\n第二行');assert.equal(await input.inputValue(),'Bold\n Tail\n第二行');
 const preview=page.locator('#slide-table-text-preview > div');assert.equal(await preview.count(),3);
 assert.equal(await preview.nth(0).locator('span').first().textContent(),'Bold');assert.equal(await preview.nth(1).locator('span').first().textContent(),' Tail');
 await input.fill('Bold\n Tail第二行');assert.equal(await input.inputValue(),'Bold\n Tail第二行');
 assert.equal(await preview.count(),2);assert.equal(await preview.nth(1).locator('span').count(),2);
 assert.equal(await preview.nth(1).locator('span').first().evaluate(e=>getComputedStyle(e).fontStyle),'italic');
 assert.equal(await preview.nth(1).locator('span').last().evaluate(e=>getComputedStyle(e).textDecorationLine),'underline');
 await page.locator('#slide-table-span-rows').fill('2');await page.locator('#slide-table-span-rows').press('Tab');
 await page.locator('#slide-table-merge').click();
 await page.waitForFunction(()=>document.querySelector('#slide-table-cells textarea[data-row="2"][data-column="3"]')?.value==='Bold\n Tail第二行\n3,3');
 await page.locator('#slide-table-apply').click();await page.waitForFunction(()=>!document.querySelector('#slide-table-dialog[open]'));
 await page.locator('#save').click();
 await until(async()=>{const t=openSlidesPptx(await readFile(slides),'native').document.slides[0].shapes[0].table;return t.cells[2][3]==='Bold\n Tail第二行\n3,3'&&t.merges.some(m=>m.row===2&&m.column===3&&m.rowCount===2);},'rich table structural save');
 const t=openSlidesPptx(await readFile(slides),'native').document.slides[0].shapes[0].table,p=t.formats['2:3'].richText;
 assert.equal(p[0].runs[0].style.bold,true);assert.equal(p[1].runs[0].style.italic,true);assert.equal(p[1].runs[1].style.underline,true);
 await close();await open(slides,'.slides-stage .slides-native-table');assert.equal(await mixed().locator('.slides-table-rich-paragraph').count(),3);
 assert.deepEqual(errors,[]);console.log('PASS PPT rich paragraphs split, join, merge, save and reopen');
 await app.close();app=undefined;
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
