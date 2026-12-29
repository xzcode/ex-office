// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,writeFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {createDocument} from '@office-ex/core';
import {openSheetsXlsx,writeSheetsXlsx} from '@office-ex/ooxml';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {verifyM52LinksXml,verifySavedM52LinksXml} from './m52-links-xml-check.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-m52h-')),profile=join(work,'profile'),file=join(work,'test.xlsx');let app;
try{
 await prepareTabbedProfile(profile);await writeFile(file,writeSheetsXlsx(createDocument('sheets','m52-native')));
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]');const errors=[];page.on('pageerror',e=>errors.push(String(e)));
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 await verifyM52LinksXml(page);
 // Intercept the system-browser action, never actually launch a browser
 // or make a network request in the acceptance test.
 await app.evaluate(({dialog,shell})=>{
   globalThis.__m52LinkCalls=[];globalThis.__m52LinkConfirm=0;
   dialog.showMessageBox=async(owner,options)=>{globalThis.__m52LinkCalls.push({kind:'confirm',detail:options.detail,defaultId:options.defaultId,cancelId:options.cancelId});return {response:globalThis.__m52LinkConfirm,checkboxChecked:false};};
   shell.openExternal=async url=>{globalThis.__m52LinkCalls.push({kind:'open',url});};
 });
 const go=async at=>{await page.locator('#sheets-address').fill(at);await page.locator('#sheets-address').press('Enter');};
 await go('BR26');await page.locator('#sheets-scroll').press('Control+Enter');
 for(let i=0;i<50;i++){if((await app.evaluate(()=>globalThis.__m52LinkCalls.length))>=1)break;await new Promise(r=>setTimeout(r,100));}
 assert.deepEqual(await app.evaluate(()=>globalThis.__m52LinkCalls),[{kind:'confirm',detail:'https://example.com/path',defaultId:0,cancelId:0}]);
 await app.evaluate(()=>{globalThis.__m52LinkConfirm=1;});
 await page.locator('#sheets-scroll').press('Control+Enter');
 for(let i=0;i<50;i++){if((await app.evaluate(()=>globalThis.__m52LinkCalls.length))>=3)break;await new Promise(r=>setTimeout(r,100));}
 assert.deepEqual(await app.evaluate(()=>globalThis.__m52LinkCalls),[{kind:'confirm',detail:'https://example.com/path',defaultId:0,cancelId:0},{kind:'confirm',detail:'https://example.com/path',defaultId:0,cancelId:0},{kind:'open',url:'https://example.com/path'}]);

 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{verifySavedM52LinksXml(openSheetsXlsx(await readFile(file),'m52-native').document);saved=true;break;}catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Native XLSX save did not complete');assert.deepEqual(errors,[]);
 console.log('PASS M52h sandboxed grid: XML spill, links and native confirmation, save');
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
