// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,writeFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {createDocument} from '@office-ex/core';
import {dateToSerial,regionalCurrencyFormat} from '@office-ex/sheets';
import {openSheetsXlsx,writeSheetsXlsx} from '@office-ex/ooxml';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {revealControl} from './ribbon-test-controls.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-m51-')),profile=join(work,'profile'),file=join(work,'test.xlsx');let app;
try{
 await prepareTabbedProfile(profile);const d=createDocument('sheets','m51-native');await writeFile(file,writeSheetsXlsx(d));
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]');const errors=[];page.on('pageerror',e=>errors.push(String(e)));
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 const region=async locale=>{await page.locator('#settings').click();await page.locator('#region').selectOption(locale);await page.locator('#settings-dialog button[value=close]').click();};
 await region('de-DE');
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 await (await revealControl(page,'#sheet-formula-mode')).selectOption('regional');
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.textContent===expected;},{at,expected});};
 await go('A1');await (await revealControl(page,'#sheet-number-format')).selectOption(regionalCurrencyFormat('de-DE').format);
 await type('A1','1.234,50 EUR');await go('A1');await page.waitForFunction(()=>document.querySelector('[data-address=A1]')?.textContent?.includes('1.234,50')&&document.querySelector('[data-address=A1]')?.textContent?.includes('EUR'));
 await go('B1');await (await revealControl(page,'#sheet-number-format')).selectOption('yyyy-mm-dd');
 await type('B1','27.11.2024');await value('B1','2024-11-27');
 await type('C1','=SUMME(A1;1,5)');await value('C1','1236');
 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{const o=openSheetsXlsx(await readFile(file),'m51-native'),s=o.document.sheets[0];assert.deepEqual(s.cells['1:1'].value,{kind:'number',value:1234.5});assert.ok(s.cells['1:1'].numberFormat.includes('EUR'));assert.deepEqual(s.cells['1:2'].value,{kind:'number',value:dateToSerial(2024,11,27)});assert.deepEqual(s.cells['1:3'].value,{kind:'formula',source:'=SUM(A1,1.5)'});saved=true;break;}catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Native XLSX save did not complete');
 const bytes=await readFile(file),status=await page.locator('#document-status').textContent();
 await region('en-US');await go('A1');await page.waitForFunction(()=>document.querySelector('[data-address=A1]')?.textContent?.includes('1,234.50')&&document.querySelector('[data-address=A1]')?.textContent?.includes('EUR'));
 await go('C1');assert.equal(await formula.inputValue(),'=SUM(A1,1.5)');assert.equal(await page.locator('#document-status').textContent(),status);assert.deepEqual(await readFile(file),bytes);assert.deepEqual(errors,[]);
 console.log('PASS M51 sandboxed native German currency/date/formula editing, canonical native save and region switch without source mutation');
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
