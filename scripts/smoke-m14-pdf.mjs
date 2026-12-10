// SPDX-License-Identifier: MIT
import {_electron as electron} from 'playwright-core';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {verifyM14Pdf} from './m14-pdf-check.mjs';
const work=await mkdtemp(join(tmpdir(),'oex-m14-pdf-')),profile=join(work,'profile');
await prepareTabbedProfile(profile);
let app;
try{
 const env={...process.env,OFFICE_EX_PROFILE_DIR:profile};delete env.ELECTRON_RUN_AS_NODE;
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env,timeout:30000});
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]',{timeout:30000});
 await page.locator('#settings').click();await page.locator('#language').selectOption('en-US');await page.locator('#document-language').selectOption('en-US');await page.locator('#settings-dialog button[value=close]').click();
 await verifyM14Pdf(page,app,work);
 await app.close();app=undefined;
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
