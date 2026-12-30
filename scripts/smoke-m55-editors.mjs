// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,rm,mkdir} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {verifyM54Workspace} from './m54-workspace-check.mjs';
import {verifyM54Writer} from './m54-writer-check.mjs';
import {verifyM54Sheets} from './m54-sheets-check.mjs';
import {verifyM54Slides} from './m54-slides-check.mjs';
import {verifyM55Workspace} from './m55-workspace-check.mjs';
const selected=process.env.OFFICE_EX_M55_EDITOR??'all';
assert.ok(['all','writer','sheets','slides','lifecycle','shared'].includes(selected));
const work=await mkdtemp(join(tmpdir(),'ex-office-m55-')),profile=join(work,'profile'),captures=process.env.OFFICE_EX_M55_OUTPUT;let app;
try{
 await prepareTabbedProfile(profile);
 if(captures)await mkdir(captures,{recursive:true});
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow(),errors=[];page.on('pageerror',e=>errors.push(String(e)));await page.waitForSelector('body[data-ready=true]');
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 await page.locator('#settings').click();await page.locator('#language').selectOption('zh-CN');await page.waitForFunction(()=>document.documentElement.lang==='zh-CN');await page.locator('#theme').selectOption('light');await page.locator('#settings-dialog button[value=close]').click();
 const checks={shared:verifyM54Workspace,writer:verifyM54Writer,sheets:verifyM54Sheets,slides:verifyM54Slides,lifecycle:verifyM55Workspace};
 for(const [name,verify]of Object.entries(checks)){
  if(selected!=='all'&&selected!==name)continue;
  await verify(page,app,work,captures);console.log('PASS M54/M55 sandboxed native '+name);
 }
 assert.deepEqual(errors,[]);
}catch(error){
 if(app&&captures){const page=await app.firstWindow().catch(()=>null);if(page)await page.screenshot({path:join(captures,'failure-'+selected+'.jpg'),type:'jpeg'}).catch(()=>{});}
 throw error;
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
