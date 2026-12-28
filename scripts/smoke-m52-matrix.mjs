// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,writeFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {createDocument} from '@office-ex/core';
import {openSheetsXlsx,writeSheetsXlsx} from '@office-ex/ooxml';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {verifyM52Matrix,verifySavedM52Matrix} from './m52-matrix-check.mjs';
import {verifyM31Formulas,verifySavedM31Formulas} from './smoke-m31-formulas.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-m52b-')),profile=join(work,'profile'),file=join(work,'test.xlsx');let app;
try{
 await prepareTabbedProfile(profile);await writeFile(file,writeSheetsXlsx(createDocument('sheets','m52-native')));
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]');const errors=[];page.on('pageerror',e=>errors.push(String(e)));
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 await verifyM31Formulas(page);
 console.log("PASS M31 formula completion, restored viewport, commit and undo/redo");
 await verifyM52Matrix(page);
 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{const savedDocument=openSheetsXlsx(await readFile(file),'m52-native').document;verifySavedM31Formulas(savedDocument);verifySavedM52Matrix(savedDocument);saved=true;break;}catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Native XLSX save did not complete');assert.deepEqual(errors,[]);
 console.log('PASS M52b sandboxed grid: matrix, frequency, regression spill and saved sources');
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
