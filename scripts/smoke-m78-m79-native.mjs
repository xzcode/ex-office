// SPDX-License-Identifier: MIT
/** Focused native rendering, edit and save test for M7.8/M7.9. */
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,copyFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {openSheetsXlsx,openSlidesPptx,openOpc} from '@office-ex/ooxml';
const work=await mkdtemp(join(tmpdir(),'office-ex-m78-m79-native-')),profile=join(work,'profile');
await prepareTabbedProfile(profile);
const excel=join(work,'diagonal.xlsx'),slides=join(work,'rich-table.pptx');
await copyFile(resolve(process.argv[2]),excel);await copyFile(resolve(process.argv[3]),slides);
const beforeX=await readFile(excel),beforeP=await readFile(slides);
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
 const background=await cell('A1').evaluate(e=>getComputedStyle(e).backgroundImage);assert.match(background,/data:image\/svg\+xml/);
 assert.match(decodeURIComponent(background),/M0 100L100 0/);assert.match(decodeURIComponent(background),/M0 0L100 100/);
 await cell('B1').dblclick();const editor=page.locator('#sheets-cell-editor');await editor.fill('37');await editor.press('Enter');
 await page.locator('#save').click();await until(async()=>openSheetsXlsx(await readFile(excel),'native').document.sheets[0].cells['1:2'].value.value===37,'XLSX native save');
 const x=await readFile(excel),xModel=openSheetsXlsx(x,'native');assert.equal(xModel.document.sheets[0].cells['1:1'].style.diagonalBorder.down,true);assert.deepEqual(openOpc(x).parts.get('xl/styles.xml'),openOpc(beforeX).parts.get('xl/styles.xml'));
 await close();await open(excel,'#sheets-scroll');assert.match(await cell('A1').evaluate(e=>getComputedStyle(e).backgroundImage),/data:image\/svg\+xml/);await close();console.log('PASS Excel diagonal actual renderer, value edit, native save and reopen');
 await open(slides,'.slides-stage .slides-native-table');
 const mixed=()=>page.locator('.slides-stage .slides-native-table .slides-table-cell[data-row="2"][data-column="3"]');
 const lines=()=>mixed().locator('.slides-table-rich-paragraph');
 assert.equal(await lines().count(),2);const spans=lines().first().locator('span');assert.equal(await spans.count(),2);
 assert.equal(await spans.first().evaluate(e=>getComputedStyle(e).fontWeight),'700');assert.equal(await spans.last().evaluate(e=>getComputedStyle(e).fontStyle),'italic');assert.equal(await spans.first().evaluate(e=>getComputedStyle(e).color),'rgb(34, 68, 102)');
 assert.equal(await lines().last().evaluate(e=>getComputedStyle(e).textAlign),'end');
 await mixed().dblclick();await page.waitForSelector('#slide-table-dialog[open]');
 await page.locator('#slide-table-cells textarea[data-row="2"][data-column="3"]').fill('Bold Native Tail\n第二行');
 await page.locator('#slide-table-apply').click();await page.waitForFunction(()=>!document.querySelector('#slide-table-dialog[open]'));
 assert.equal(await lines().first().locator('span').last().textContent(),' Native Tail');
 await page.locator('#save').click();await until(async()=>openSlidesPptx(await readFile(slides),'native').document.slides[0].shapes[0].table.cells[2][3]==='Bold Native Tail\n第二行','PPTX native save');
 const p=await readFile(slides),pModel=openSlidesPptx(p,'native').document.slides[0].shapes[0].table.formats['2:3'].richText;
 assert.equal(pModel[0].runs[0].style.bold,true);assert.equal(pModel[0].runs[1].style.italic,true);assert.equal(pModel[0].runs[1].text,' Native Tail');assert.equal(pModel[0].endStyle.fontSize,228600);
 for(const [name,data] of openOpc(beforeP).parts)if(name!=='ppt/slides/slide1.xml')assert.deepEqual(openOpc(p).parts.get(name),data,name);
 await close();await open(slides,'.slides-stage .slides-native-table');assert.equal(await lines().first().locator('span').last().textContent(),' Native Tail');assert.deepEqual(errors,[]);console.log('PASS PPT rich table actual renderer, mixed font text edit, native save and reopen');
 await app.close();app=undefined;
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
