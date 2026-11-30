// SPDX-License-Identifier: MIT
/** Native semantic-edit regression. Use a synthetic or redacted producer DOCX.
 * Never edits the supplied source or records document content in its report. */
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,mkdir,copyFile,readFile,writeFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {openWriterDocx,openOpc} from '@office-ex/ooxml';
import {writerEmbeddedWorkbookAnchors} from '@office-ex/core';
import {prepareTabbedProfile} from './tabbed-test-profile.mjs';
import {revealControl} from './ribbon-test-controls.mjs';
const work=await mkdtemp(join(tmpdir(),'office-ex-m7-producer-')),profile=join(work,'profile'),file=join(work,'producer.docx');
const checks=[];let app;
const check=s=>{checks.push(s);console.log('PASS',s);};
const text=p=>p.runs.filter(r=>r.type==='text').map(r=>r.text).join('');
const body=d=>d.sections.flatMap(s=>s.blocks).find(b=>b.type==='paragraph'&&text(b).length>0);
const cell=d=>d.sections.flatMap(s=>s.blocks).find(b=>b.type==='table').rows[0].cells[0].blocks[0];
async function wait(fn,label){const end=Date.now()+45000;while(Date.now()<end){try{if(await fn())return;}catch{}await new Promise(r=>setTimeout(r,150));}throw Error('Timed out '+label);}
try{
 assert.ok(process.argv[2],'Supply a synthetic or redacted producer DOCX');
 await copyFile(resolve(process.argv[2]),file);await prepareTabbedProfile(profile);
 const original=await readFile(file),source=openWriterDocx(original,'producer-native','Producer'),baseline=openOpc(original);
 const first=body(source.document),firstCell=cell(source.document);
 const bodyExpected=text(first)+' M7',cellExpected=text(firstCell)+' M7';
 app=await electron.launch({chromiumSandbox:true,args:[...(process.env.OFFICE_EX_HEADLESS==='1'?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop')],env:{...process.env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]');
 const prefs=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences());
 assert.ok(prefs.sandbox&&prefs.contextIsolation&&!prefs.nodeIntegration&&prefs.webSecurity);
 const errors=[];page.on('pageerror',()=>errors.push('renderer error'));
 const open=async()=>{await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);await page.locator('#open').click();await page.waitForSelector('#writer-native-page',{state:'attached',timeout:45000});await page.waitForTimeout(1500);if(!await page.locator('#writer-native-page').isVisible())throw Error('Page layout unavailable: '+await page.locator('#message').getAttribute('title'));};
 await open();check('Complex producer DOCX opens in semantic page mode');
 await revealControl(page,'#draft-text');
 const para=page.locator('textarea[data-paragraph-id="'+first.id+'"]'),entry=page.locator('textarea[data-paragraph-id="'+firstCell.id+'"]');
 await para.fill(bodyExpected);await entry.click();await entry.fill(cellExpected);await entry.press('Tab');
 await page.locator('#save').click();
 await wait(async()=>{const d=openWriterDocx(await readFile(file),'producer-native','Producer').document;return text(body(d))===bodyExpected&&text(cell(d))===cellExpected;},'native semantic save');
 const result=openWriterDocx(await readFile(file),'producer-native','Producer').document,after=openOpc(await readFile(file));
 for(const [name,data]of baseline.parts)if(name!==baseline.mainPart)assert.deepEqual(after.parts.get(name),data,'Ancillary package part changed');
 assert.equal(writerEmbeddedWorkbookAnchors(result).length,writerEmbeddedWorkbookAnchors(source.document).length);
 check('Real desktop body/cell edits preserve all ancillary parts and workbook anchors');
 await page.locator('.tab[aria-selected=true] .tab-close').click();await wait(()=>page.locator('.tab').count().then(n=>n===0),'close');
 await open();await revealControl(page,'#draft-text');
 assert.equal(await para.inputValue(),bodyExpected);assert.equal(await entry.inputValue(),cellExpected);assert.deepEqual(errors,[]);
 check('Saved DOCX reopens editable, without renderer errors');
 await app.close();app=undefined;
 await mkdir('out/m7',{recursive:true});await writeFile('out/m7/native-producer-docx.json',JSON.stringify({schema:1,platform:process.platform,arch:process.arch,sandbox:true,checks,status:'passed'},null,2)+'\n');
}finally{if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});}
