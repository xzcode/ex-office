// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,writeFile,readFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {createDocument,DocumentSession} from '@office-ex/core';
import {createPivotTable} from '@office-ex/sheets';
import {openSheetsXlsx,writeSheetsXlsx} from '@office-ex/ooxml';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {verifyM52TextPivot,verifySavedM52TextPivot} from './m52-text-pivot-check.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-m52f-')),profile=join(work,'profile'),file=join(work,'test.xlsx');let app;
try{
 await prepareTabbedProfile(profile);
 const d=createDocument('sheets','m52-native');d.sheets[0].name='Data';
 for(const [i,row]of [['Region','Amount'],['East',10],['West',20],['East',30]].entries())for(const [j,value]of row.entries())d.sheets[0].cells[(i+1)+':'+(j+1)]={value:{kind:typeof value==='number'?'number':'string',value}};
 const session=new DocumentSession(d);
 session.execute(createPivotTable(session.snapshot(),'sheet-2',{name:'NativePivot',sourceSheetId:'sheet-1',source:{row:1,column:1,rowCount:4,columnCount:2},rowField:0,valueField:1,aggregate:'sum',caption:'Sum of Amount',totalCaption:'Grand Total',allCaption:'(All)',blankCaption:'(blank)',row:1,column:1},'Report'));
 await writeFile(file,writeSheetsXlsx(session.snapshot().document));
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]');const errors=[];page.on('pageerror',e=>errors.push(String(e)));
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 await page.getByRole('tab',{name:'Report',exact:true}).click();
 await verifyM52TextPivot(page);
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&c.textContent===expected;},{at,expected});};
 await type('F10','=GETPIVOTDATA("Amount",A1)');await type('F11','=GETPIVOTDATA("Amount",A1,"Region","East")');
 await value('F10','60');await value('F11','40');
 await page.locator('.sheet-tabs').getByRole('tab',{name:'Data',exact:true}).click();await type('B2','40');
 await page.getByRole('tab',{name:'Report',exact:true}).click();await value('F10','90');await value('F11','70');

 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{const opened=openSheetsXlsx(await readFile(file),'m52-native');verifySavedM52TextPivot(opened.document);const report=opened.document.sheets.find(s=>s.name==='Report');assert.equal(report.cells['10:6']?.value.source,'=GETPIVOTDATA("Amount",A1)');assert.equal(new Map(opened.cachedValues).get(report.id+'!10:6').value,90);saved=true;break;}catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Native XLSX save did not complete');assert.deepEqual(errors,[]);
 console.log('PASS M52f sandboxed grid: all text/CELL functions, actual pivot source edit, dependent query and native save');
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
