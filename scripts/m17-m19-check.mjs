// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
import {verifyCommandSearch} from './m11-m13-check.mjs';

export async function verifyM19Ribbon(page,{denseTab,searchTarget,searchQuery,closeSelector}){
 const ribbon=page.locator('.office-ribbon'),panels=ribbon.locator('.office-ribbon-panels'),toggle=page.locator('#ribbon-collapse');
 await toggle.waitFor({state:'visible'});
 assert.equal(await toggle.getAttribute('aria-expanded'),'true');
 const before=await ribbon.boundingBox();
 await toggle.click();assert.equal(await toggle.getAttribute('aria-expanded'),'false');assert.equal(await panels.isVisible(),false);
 const after=await ribbon.boundingBox();assert.ok(before.height-after.height>=64,'Collapsed ribbon must recover document workspace');
 await toggle.press('Control+F1');assert.equal(await panels.isVisible(),true);
 await toggle.click();
 // Real command search must reveal the panel from collapsed mode.
 await verifyCommandSearch(page,searchTarget,searchQuery);
 assert.equal(await toggle.getAttribute('aria-expanded'),'true');assert.equal(await panels.isVisible(),true);
 await page.locator(closeSelector).click();
 if(denseTab){
  const tab=page.locator('.office-ribbon-tab[data-ribbon-tab="'+denseTab+'"]');
  await tab.click();
  const result=await page.locator('.office-ribbon-panel:not([hidden]) .office-ribbon-tools.is-dense').evaluateAll(groups=>groups.map(g=>{
   const title=g.parentElement.querySelector('.office-ribbon-group-title').getBoundingClientRect();
   return {rows:g.children.length,overlap:[...g.children].some(r=>r.getBoundingClientRect().bottom>title.top+1)};
  }));
  assert.ok(result.length>0,'Expected a dense three-row ribbon group');
  assert.ok(result.every(g=>g.rows>=3&&!g.overlap),'Dense commands must not overlap group captions');
 }
}
export async function verifyM17Sheets(page){
 const tabs=page.locator('.sheet-tabs [role=tab]'),address=page.locator('#sheets-address'),scroll=page.locator('#sheets-scroll');
 const cell=a=>page.locator('[data-address="'+a+'"]');
 const go=async a=>{await address.fill(a);await address.press('Enter');};
 // Leave the earlier native filter fixture unchanged; use a separate sheet.
 await tabs.first().click();await page.locator('#sheet-add').click();
 const original=await page.locator('.sheet-tabs [role=tab][aria-selected=true]').getAttribute('data-sheet-id');
 await go('A1');await scroll.evaluate(node=>{
  const data=new DataTransfer();data.setData('text/plain','2\t=A1*3');node.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));
 });
 await page.waitForFunction(()=>document.querySelector('[data-address=B1]')?.textContent==='6');
 await go('A1:A4');await (await revealControl(page,'#sheet-fill-series')).click();
 await page.locator('#sheet-fill-series-dialog').waitFor({state:'visible'});
 await page.locator('#sheet-series-step').fill('2');await page.locator('#sheet-series-apply').click();
 await page.locator('#sheet-fill-series-dialog').waitFor({state:'hidden'});await page.waitForFunction(()=>document.querySelector('[data-address=A4]')?.textContent==='8');
 await go('A1');await (await revealControl(page,'#sheet-bold')).click();
 const copy=async a=>{await go(a);await scroll.evaluate(node=>{const data=new DataTransfer();node.dispatchEvent(new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true}));});};
 async function special(source,target,mode){
  await copy(source);await go(target);const control=await revealControl(page,'#sheet-paste-special');assert.ok(await control.isEnabled());
  await control.click();await page.locator('#sheet-paste-special-dialog').waitFor({state:'visible'});
  await page.locator('#sheet-paste-special-mode').selectOption(mode);await page.locator('#sheet-paste-special-apply').click();
  await page.locator('#sheet-paste-special-dialog').waitFor({state:'hidden'});
 }
 await page.waitForFunction(()=>document.querySelector('[data-address=B1]')?.textContent==='6');
 await special('B1','C1','values');await page.waitForFunction(()=>document.querySelector('[data-address=C1]')?.textContent==='6');
 await go('C1');assert.equal(await page.locator('#sheets-formula').inputValue(),'6');
 await special('A1','C1','formats');await page.waitForFunction(()=>document.querySelector('[data-address=C1]')?.textContent==='6'&&getComputedStyle(document.querySelector('[data-address=C1]')).fontWeight==='700');
 await (await revealControl(page,'#sheet-duplicate')).click();await page.locator('#sheet-duplicate-dialog').waitFor({state:'visible'});
 await page.locator('#sheet-copy-name').fill('M17 Copy');await page.locator('#sheet-duplicate-apply').click();await page.locator('#sheet-duplicate-dialog').waitFor({state:'hidden'});
 const selected=page.locator('.sheet-tabs [role=tab][aria-selected=true]');
 assert.equal(await selected.textContent(),'M17 Copy');const duplicate=await selected.getAttribute('data-sheet-id');assert.notEqual(duplicate,original);
 await page.waitForFunction(()=>document.querySelector('[data-address=A4]')?.textContent==='8'&&document.querySelector('[data-address=C1]')?.textContent==='6');
 await selected.press('ArrowLeft');assert.equal(await selected.getAttribute('data-sheet-id'),original);
 await selected.press('ArrowRight');assert.equal(await selected.getAttribute('data-sheet-id'),duplicate);
 await page.locator('#undo').click();assert.equal(await tabs.filter({hasText:'M17 Copy'}).count(),0);
 await page.locator('#redo').click();await tabs.filter({hasText:'M17 Copy'}).click();await page.waitForFunction(()=>document.querySelector('[data-address=A4]')?.textContent==='8');
 await verifyM19Ribbon(page,{searchTarget:'sheet-find-open',searchQuery:'find',closeSelector:'#sheet-find-close'});
 return {sheetName:'M17 Copy'};
}

export async function verifyM18Slides(page){
 const thumbs=page.locator('.slides-thumbnail[data-slide-id]'),ids=await thumbs.evaluateAll(v=>v.map(e=>e.dataset.slideId));
 assert.equal(ids.length,3);
 await thumbs.nth(1).click();await (await revealControl(page,'#slide-hide')).click();assert.equal(await thumbs.nth(1).getAttribute('data-hidden'),'true');
 await (await revealControl(page,'#slide-present-beginning')).click();
 const dialog=page.locator('dialog.slides-presentation'),screen=dialog.locator('.slides-transition-screen');await dialog.waitFor({state:'visible'});
 assert.equal(await screen.getAttribute('data-slide-id'),ids[0]);await dialog.press('ArrowRight');assert.equal(await screen.getAttribute('data-slide-id'),ids[2]);await dialog.press('Escape');await dialog.waitFor({state:'hidden'});
 // Starting from a hidden slide starts at the next visible slide.
 await thumbs.nth(1).click();await (await revealControl(page,'#slide-present')).click();await dialog.waitFor({state:'visible'});assert.equal(await screen.getAttribute('data-slide-id'),ids[2]);await dialog.press('Escape');await dialog.waitFor({state:'hidden'});
 await thumbs.nth(1).press('Home');assert.equal(await thumbs.first().getAttribute('aria-current'),'true');
 await thumbs.first().press('End');assert.equal(await thumbs.last().getAttribute('aria-current'),'true');
 const preset=await revealControl(page,'#slide-size-preset'),original=await preset.inputValue();
 await preset.selectOption('portrait');await page.locator('#slide-size-confirm').waitFor({state:'visible'});await page.locator('#slide-size-confirm-apply').click();await page.locator('#slide-size-confirm').waitFor({state:'hidden'});assert.equal(await preset.inputValue(),'portrait');
 await page.locator('#undo').click();assert.equal(await (await revealControl(page,'#slide-size-preset')).inputValue(),original);
 await verifyM19Ribbon(page,{denseTab:'arrange',searchTarget:'slides-find-open',searchQuery:'find',closeSelector:'#document-find-close'});
 return {hiddenIndex:1};
}
export async function verifySavedM17Sheets(document,{sheetName}){
 const copy=document.sheets.find(s=>s.name===sheetName);assert.ok(copy,'Native duplicate worksheet must survive save');
 assert.deepEqual(copy.cells['4:1'].value,{kind:'number',value:8});assert.deepEqual(copy.cells['1:3'].value,{kind:'number',value:6});assert.equal(copy.cells['1:3'].style?.bold,true);
}
export function verifySavedM18Slides(document,{hiddenIndex}){
 assert.equal(document.slides[hiddenIndex].hidden,true);
 assert.equal(document.slides.filter(s=>!s.hidden).length,document.slides.length-1);
}
