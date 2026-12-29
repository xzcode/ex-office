// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,writeFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {createDocument} from '@office-ex/core';
import {openSheetsXlsx,writeSheetsXlsx} from '@office-ex/ooxml';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-m52i-')),profile=join(work,'profile'),file=join(work,'test.xlsx');let app;
const font={fontFamily:'Noto Sans JP',fontSize:76200,bold:false,italic:false,underline:false};
const annotated=(value,text)=>({kind:'string',value,phonetic:{runs:[{start:0,end:value.length,text}],font,type:'fullwidthKatakana',alignment:'center'}});
try{
 await prepareTabbedProfile(profile);
 const d=createDocument('sheets','m52-phonetic-native'),s=d.sheets[0];
 s.cells['1:1']={value:annotated('東京','トウキョウ')};
 s.cells['2:1']={value:annotated('大阪','オオサカ')};
 await writeFile(file,writeSheetsXlsx(d));
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]');const errors=[];page.on('pageerror',e=>errors.push(String(e)));
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&c.textContent===expected;},{at,expected});};
 await type('B1','=PHONETIC(A1)');await value('B1','トウキョウ');
 await type('B2','=PHONETIC(A2)');await value('B2','オオサカ');
 await type('C1','=A1');await value('C1','東京');
 await type('A2','ABC');await value('B2','ABC');await value('B1','トウキョウ');
 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{
 const opened=openSheetsXlsx(await readFile(file),'m52-phonetic-native'),sh=opened.document.sheets[0];
 assert.deepEqual(sh.cells['1:1'].value,annotated('東京','トウキョウ'));
 assert.deepEqual(sh.cells['2:1'].value,{kind:'string',value:'ABC'});
 assert.equal(sh.cells['1:2'].value.source,'=PHONETIC(A1)');
 assert.deepEqual(new Map(opened.cachedValues).get(sh.id+'!1:2'),{kind:'string',value:'トウキョウ'});
 assert.deepEqual(new Map(opened.cachedValues).get(sh.id+'!2:2'),{kind:'string',value:'ABC'});
 saved=true;break;
 }catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Native annotated XLSX save did not complete');assert.deepEqual(errors,[]);
 console.log('PASS M52i sandboxed grid: stored phonetics, scalar reference, dependent recalc and native XLSX save');
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
