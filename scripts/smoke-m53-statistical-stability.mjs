// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {verifyM53StatisticalStability} from './m53-statistical-stability-check.mjs';
const work=await mkdtemp(join(tmpdir(),'ex-office-m53-statistics-')),profile=join(work,'profile');let app;
try{
 await prepareTabbedProfile(profile);
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow(),errors=[];page.on('pageerror',e=>errors.push(String(e)));await page.waitForSelector('body[data-ready=true]');
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());
 assert.equal(prefs.sandbox,true);assert.equal(prefs.contextIsolation,true);assert.equal(prefs.nodeIntegration,false);
 await verifyM53StatisticalStability(page,app,work);assert.deepEqual(errors,[]);
 console.log('PASS M53 sandboxed statistical grid: tail quantiles, binomial jumps, centered regression spill, dependent recalc and native save/close');
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}

