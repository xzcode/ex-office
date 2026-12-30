// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,mkdir} from 'node:fs/promises';
import {join} from 'node:path';
import {openSheetsXlsx} from '@office-ex/ooxml';
export async function verifyM54Workspace(page,app,work,captureDir){
 const oldSize=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].getSize());
 const size=async(w,h)=>{await app.evaluate(({BrowserWindow},s)=>BrowserWindow.getAllWindows()[0].setSize(...s),[w,h]);};
 const selected=()=>page.locator('#tablist .tab[aria-selected=true]');
 const selectKind=async kind=>{await page.locator('#document-switcher').click();await page.locator('#document-switcher-dialog').waitFor();const id=await page.locator('#tablist .tab[data-editor-kind="'+kind+'"]').first().getAttribute('data-tab-id');await page.locator('.document-switcher-row[data-tab-id="'+id+'"]').click();await page.waitForFunction(k=>document.querySelector('#content').dataset.editor===k,kind);};
 const offset=()=>page.locator('.office-ribbon-panel:not([hidden])').evaluate(el=>Math.abs(el.scrollLeft));
 const open=async format=>{await page.locator('#home').click();await page.locator('#new-'+format).click();await page.locator('.office-ribbon').waitFor();};
 const go=async at=>{await page.locator('#sheets-address').fill(at);await page.locator('#sheets-address').press('Enter');};
 const enter=async(at,v)=>{await go(at);await page.locator('#sheets-formula').fill(v);await page.locator('#sheets-formula').press('Enter');};
 const snap=async name=>{if(captureDir){await mkdir(captureDir,{recursive:true});await page.evaluate(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))));await page.screenshot({path:join(captureDir,name+'.jpg'),type:'jpeg',quality:88});}};
 const checkFrame=async kind=>{
  const measure=await page.evaluate(()=>{
   const app=document.querySelector('#app').getBoundingClientRect(),main=document.querySelector('#app>main').getBoundingClientRect(),footer=document.querySelector('footer').getBoundingClientRect(),content=document.querySelector('#content').getBoundingClientRect(),ribbon=document.querySelector('.office-ribbon').getBoundingClientRect();
   return {width:innerWidth,height:innerHeight,bodyWidth:document.body.scrollWidth,bodyHeight:document.body.scrollHeight,appBottom:app.bottom,mainBottom:main.bottom,footerBottom:footer.bottom,contentBottom:content.bottom,ribbonHeight:ribbon.height,ids:[...document.querySelectorAll('[id]')].map(x=>x.id)};
  });
  assert.ok(measure.bodyWidth<=measure.width+1&&measure.bodyHeight<=measure.height+1,kind+' outer viewport '+JSON.stringify(measure));
  assert.ok(measure.footerBottom<=measure.height+1&&measure.footerBottom>measure.contentBottom,kind+' footer clipping');
  assert.ok(measure.ribbonHeight<155,kind+' ribbon height '+measure.ribbonHeight);
  assert.equal(new Set(measure.ids).size,measure.ids.length,kind+' duplicate IDs');
  assert.equal(await page.locator('#brand-name').isVisible(),true,kind+' visible product name at narrow width');
  for(const id of ['home','save','about']){const box=await page.locator('#'+id).boundingBox();assert.ok(box&&box.x>=0&&box.x+box.width<=measure.width+1,kind+' titlebar control clipped: '+id);}
 };
 await size(880,640);
 await app.evaluate(({dialog})=>{dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});});
 for(const [kind,format] of [['writer','docx'],['sheets','xlsx'],['slides','pptx']]){
  await open(format);await page.waitForFunction(k=>document.querySelector('#content').dataset.editor===k,kind);
  await page.locator('#ribbon-scroll-next:not([hidden]):not(:disabled)').waitFor();
  assert.equal(await page.locator('#ribbon-scroll-previous').isDisabled(),true);
  await page.locator('#ribbon-scroll-next').click();await page.waitForFunction(()=>Math.abs(document.querySelector('.office-ribbon-panel:not([hidden])').scrollLeft)>80);
  const remembered=await offset();
  await page.locator('.office-ribbon-tab[data-ribbon-tab=view]').click();
  await page.locator('.office-ribbon-tab[data-ribbon-tab=home]').click();
  await page.waitForFunction(value=>Math.abs(Math.abs(document.querySelector('.office-ribbon-panel:not([hidden])').scrollLeft)-value)<3,remembered);
  await page.locator('#ribbon-collapse').click();assert.equal(await page.locator('.office-ribbon-panels').isVisible(),false);
  await page.locator('#ribbon-collapse').click();await page.waitForFunction(value=>Math.abs(Math.abs(document.querySelector('.office-ribbon-panel:not([hidden])').scrollLeft)-value)<3,remembered);
  for(let i=0;i<16&&await page.locator('#ribbon-scroll-previous').isEnabled();i++){await page.locator('#ribbon-scroll-previous').click();await page.evaluate(()=>new Promise(requestAnimationFrame));}
  await page.waitForFunction(()=>Math.abs(document.querySelector('.office-ribbon-panel:not([hidden])').scrollLeft)<2);
  await checkFrame(kind);await snap(kind+'-narrow');
 }
 assert.equal(await page.locator('#document-switcher').isVisible(),true);
 assert.equal(await page.locator('#tablist .tab').count(),3);
 await selectKind('sheets');await page.locator('#sheets-scroll').waitFor();
 const tabId=await selected().getAttribute('data-tab-id');
 const originalTab=await selected().elementHandle();
 const originalGrid=await page.locator('#sheets-scroll').elementHandle();
 // Reclick must not replace the workspace or the tab.
 await selected().click();assert.equal(await originalGrid.evaluate(el=>el.isConnected),true);
 await enter('A1','21');await enter('B1','=A1*2');
 await page.waitForFunction(()=>document.querySelector('[data-address=B1]')?.textContent==='42');
 assert.equal(await originalTab.evaluate(el=>el.isConnected),true,'chrome updates preserve original tab node');
 await page.locator('#ribbon-scroll-next').click();const prior=await offset();assert.ok(prior>0);
 // A real command search uses the selected actual input and focuses it,
 // without moving the editor to a stale tab after command activation.
 await page.locator('#ribbon-command-search').click();
 const input=page.locator('#ribbon-command-query');await input.fill('sheet font size');
 await input.press('Escape');await input.waitFor({state:'hidden'});
 // close() hides the dialog synchronously; removal and focus restoration
 // occur in its queued native close event. Wait for that lifecycle to finish.
 await page.locator('#ribbon-command-dialog').waitFor({state:'detached',timeout:10000});
 await page.waitForFunction(()=>document.activeElement===document.querySelector('#ribbon-command-search'),null,{timeout:10000});
 assert.equal(await page.locator('#ribbon-command-search').evaluate(el=>document.activeElement===el),true,'Escape closes a populated command search and restores focus');
 await page.locator('#ribbon-command-search').click();await input.fill('sheet font size');
 const result=page.locator('.office-command-result[data-command-target="sheet-font-size"]');
 await result.waitFor();assert.equal(await input.getAttribute('role'),'combobox');
 const target=await input.getAttribute('aria-activedescendant');assert.ok(target);
 await result.click();await page.waitForFunction(()=>document.activeElement?.id==='sheet-font-size');
 await page.locator('#sheets-scroll').focus();
 await page.locator('#ribbon-scroll-next').click();await page.waitForFunction(()=>Math.abs(document.querySelector('.office-ribbon-panel:not([hidden])').scrollLeft)>50);
 const priorSwitch=await offset();
 await selectKind('slides');await selectKind('sheets');
 await page.waitForFunction(v=>Math.abs(Math.abs(document.querySelector('.office-ribbon-panel:not([hidden])').scrollLeft)-v)<3,priorSwitch);
 assert.equal(await selected().getAttribute('data-tab-id'),tabId);
 // Background close must leave active editor alive, not just its tab.
 const grid=await page.locator('#sheets-scroll').elementHandle();
 await page.locator('#tablist .tab[data-editor-kind=writer] .tab-close').click();await page.waitForFunction(()=>document.querySelectorAll('#tablist .tab').length===2);
 assert.equal(await grid.evaluate(el=>el.isConnected),true);
 assert.equal(await selected().getAttribute('data-tab-id'),tabId);
 // Keyboard switching and local native save.
 await selected().focus();await page.keyboard.press('End');await page.waitForFunction(()=>document.querySelector('#content').dataset.editor==='slides');
 await selected().focus();await page.keyboard.press('Home');await page.waitForFunction(()=>document.querySelector('#content').dataset.editor==='sheets');
 const workbook=join(work,'m54-workbench.xlsx');
 await app.evaluate(({dialog},filePath)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath});},workbook);
 await page.locator('#save').click();
 await page.waitForFunction(()=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent==='m54-workbench.xlsx'&&!document.querySelector('#save').disabled);
 const saved=openSheetsXlsx(await readFile(workbook),'m54-workspace'),sheet=saved.document.sheets[0];
 assert.equal(sheet.cells['1:2'].value.source,'=A1*2');assert.equal(new Map(saved.cachedValues).get(sheet.id+'!1:2').value,42);
 // Real dark/RTL layout: previous and next are logical, not hard-coded
 // physical directions; restore the settings used by the packaged run.
 const old=await page.evaluate(()=>({language:document.documentElement.lang,theme:document.documentElement.dataset.theme}));
 await page.locator('#settings').click();const settings=page.locator('#settings-dialog');
 const oldLanguage=await page.locator('#language').inputValue(),oldTheme=await page.locator('#theme').inputValue();
 await page.locator('#language').selectOption('ar');await page.waitForFunction(()=>document.documentElement.dir==='rtl');
 await page.locator('#theme').selectOption('dark');await page.waitForFunction(()=>document.documentElement.dataset.theme==='dark');
 await settings.locator('button[value=close]').click();
 await page.locator('.office-ribbon-tab[data-ribbon-tab=home]').click();await checkFrame('RTL dark');
 const next=page.locator('#ribbon-scroll-next'),prev=page.locator('#ribbon-scroll-previous');
 await next.waitFor();if(await prev.isEnabled()){await prev.click();await page.evaluate(()=>new Promise(requestAnimationFrame));}
 if(await next.isEnabled()){const x=await offset();await next.click();await page.waitForFunction(x=>Math.abs(document.querySelector('.office-ribbon-panel:not([hidden])').scrollLeft)>x,x);}
 await snap('sheets-rtl-dark');
 await page.locator('#settings').click();await page.locator('#language').selectOption(oldLanguage);await page.waitForFunction(lang=>document.documentElement.lang===lang,old.language);await page.locator('#theme').selectOption(oldTheme);await settings.locator('button[value=close]').click();
 while(await selected().count()){
  const before=await page.locator('#tablist .tab').count();await selected().locator('.tab-close').click();
  await page.waitForFunction(n=>document.querySelectorAll('#tablist .tab').length<n,before);
 }
 await page.waitForFunction(()=>document.querySelectorAll('#tablist .tab').length===0);
 await size(...oldSize);
}
