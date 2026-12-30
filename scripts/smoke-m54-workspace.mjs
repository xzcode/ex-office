// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {verifyM54Workspace} from './m54-workspace-check.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-m54-')),profile=join(work,'profile'),captures=process.env.OFFICE_EX_M54_OUTPUT;let app;
try{
 await prepareTabbedProfile(profile);
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow(),errors=[];page.on('pageerror',e=>errors.push(String(e)));await page.waitForSelector('body[data-ready=true]');
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 await page.locator('#settings').click();await page.locator('#language').selectOption('zh-CN');await page.waitForFunction(()=>document.documentElement.lang==='zh-CN');await page.locator('#theme').selectOption('light');await page.locator('#settings-dialog button[value=close]').click();
 await verifyM54Workspace(page,app,work,captures);assert.deepEqual(errors,[]);
 console.log('PASS M54 real sandboxed three-editor narrow viewport, ribbon paging, stable tab identity, document switching, command focus, save and RTL dark');
} catch(e){if(app&&captures){const p=await app.firstWindow().catch(()=>null);if(p)await p.screenshot({path:join(captures,'failure.jpg'),type:'jpeg'}).catch(()=>{});}throw e;}
finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
