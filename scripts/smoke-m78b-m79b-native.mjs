// SPDX-License-Identifier: MIT
/** Verify actual diagonal dialog and selected-text table formatting controls. */
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {revealControl} from './ribbon-test-controls.mjs';
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,copyFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {openSheetsXlsx,openSlidesPptx} from '@office-ex/ooxml';
const work=await mkdtemp(join(tmpdir(),'office-ex-m78b-m79b-native-')),profile=join(work,'profile');
await prepareTabbedProfile(profile);
const excel=join(work,'diagonal.xlsx'),slides=join(work,'rich-table.pptx');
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
 const editDiagonal=async(address,direction,line,color)=>{
  await page.locator('#sheets-scroll .sheets-cell[data-address="'+address+'"]').click();
  await (await revealControl(page,'#sheet-diagonal-open')).click();await page.waitForSelector('#sheet-diagonal-dialog[open]');
  await page.locator('#sheet-diagonal-direction').selectOption(direction);
  if(direction!=='none'){await page.locator('#sheet-diagonal-line').selectOption(line);await page.locator('#sheet-diagonal-color').fill(color);}
  await page.locator('#sheet-diagonal-apply').click();await page.waitForFunction(()=>!document.querySelector('#sheet-diagonal-dialog[open]'));
 };
 await open(excel,'#sheets-scroll');await editDiagonal('B1','both','mediumDashDot','#1f50a0');await editDiagonal('A1','none');
 const cell=addr=>page.locator('#sheets-scroll .sheets-cell[data-address="'+addr+'"]');
 assert.match(await cell('B1').evaluate(e=>getComputedStyle(e).backgroundImage),/data:image\/svg\+xml/);
 assert.equal(await cell('A1').evaluate(e=>getComputedStyle(e).backgroundImage),'none');
 await page.locator('#save').click();
 await until(async()=>{const x=openSheetsXlsx(await readFile(excel),'native').document.sheets[0].cells;return x['1:2'].style?.diagonalBorder?.line==='mediumDashDot'&&!x['1:1'].style?.diagonalBorder;},'diagonal edit save');
 const x=openSheetsXlsx(await readFile(excel),'native').document.sheets[0].cells;
 assert.equal(x['1:1'].style.borderEdges.bottom.line,'double');assert.equal(x['1:2'].style.diagonalBorder.up,true);assert.equal(x['1:2'].style.diagonalBorder.down,true);assert.equal(x['1:2'].style.diagonalBorder.color.blue,160);
 await close();await open(excel,'#sheets-scroll');assert.match(await cell('B1').evaluate(e=>getComputedStyle(e).backgroundImage),/data:image\/svg\+xml/);await close();
 console.log('PASS Excel diagonal dialog applies, clears, preserves outline and reopens');
 await open(slides,'.slides-stage .slides-native-table');
 const mixed=()=>page.locator('.slides-stage .slides-native-table .slides-table-cell[data-row="2"][data-column="3"]');
 await mixed().dblclick();await page.waitForSelector('#slide-table-dialog[open]');
 const input=page.locator('#slide-table-cells textarea[data-row="2"][data-column="3"]');
 await input.focus();await input.press('Control+Home');for(let i=0;i<4;i++)await input.press('Shift+ArrowRight');
 await page.waitForFunction(()=>document.querySelector('#slide-table-text-scope')?.dataset.scope==='text');
 assert.deepEqual(await input.evaluate(e=>[e.selectionStart,e.selectionEnd]),[0,4]);
 await page.locator('#slide-table-underline').click();
 const preview=page.locator('#slide-table-text-preview > div').first().locator('span');
 assert.match(await preview.first().evaluate(e=>getComputedStyle(e).textDecorationLine),/underline/);
 assert.equal(await preview.last().evaluate(e=>getComputedStyle(e).textDecorationLine),'none');
 assert.equal(await preview.first().textContent(),'Bold');assert.equal(await preview.last().textContent(),' Tail');
 await page.locator('#slide-table-text-color').fill('#168033');
 await page.waitForFunction(()=>getComputedStyle(document.querySelector('#slide-table-text-preview > div > span')).color==='rgb(22, 128, 51)');
 assert.equal(await preview.last().evaluate(e=>getComputedStyle(e).color),'rgb(140, 20, 40)');
 await page.locator('#slide-table-apply').click();await page.waitForFunction(()=>!document.querySelector('#slide-table-dialog[open]'));
 await page.locator('#save').click();
 await until(async()=>{const t=openSlidesPptx(await readFile(slides),'native').document.slides[0].shapes[0].table;return t.formats['2:3'].richText[0].runs[0].style.color.green===128;},'selected text save');
 const f=openSlidesPptx(await readFile(slides),'native').document.slides[0].shapes[0].table.formats['2:3'].richText;
 assert.equal(f[0].runs[0].style.underline,true);assert.equal(f[0].runs[1].style.underline,undefined);assert.equal(f[0].runs[1].style.italic,true);assert.equal(f[0].endStyle.fontSize,228600);
 await close();await open(slides,'.slides-stage .slides-native-table');
 const saved=mixed().locator('.slides-table-rich-paragraph').first().locator('span');assert.match(await saved.first().evaluate(e=>getComputedStyle(e).textDecorationLine),/underline/);assert.equal(await saved.last().evaluate(e=>getComputedStyle(e).textDecorationLine),'none');
 assert.deepEqual(errors,[]);console.log('PASS PPT selected-text formatting, preview, source save and reopen');
 await app.close();app=undefined;
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
