// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';

export async function verifyM26Writer(page){
 const input=page.locator('#writer-page-input'),paper=page.locator('#writer-native-page');
 await input.focus();assert.equal(await page.locator('#undo').isEnabled(),false);
 await page.keyboard.insertText('Source Target');
 await input.press('Home');for(let i=0;i<6;i++)await input.press('Shift+ArrowRight');
 await (await revealControl(page,'#writer-bold')).click();
 const brush=await revealControl(page,'#writer-format-brush');await brush.click();assert.equal(await brush.getAttribute('aria-pressed'),'true');
 const coords=await paper.evaluate(root=>{
  const spans=[...root.querySelectorAll('.writer-native-paragraph span')].filter(e=>e.textContent.includes('Target'));
  const span=spans.at(-1),text=span.firstChild,offset=text.textContent.indexOf('Target'),range=document.createRange();
  range.setStart(text,offset);range.setEnd(text,offset+6);const r=range.getBoundingClientRect();
  return {x:r.left+.1,y:r.top+r.height/2,right:r.right-.1};
 });
 await page.mouse.move(coords.x,coords.y);await page.mouse.down();await page.mouse.move(coords.right,coords.y,{steps:6});await page.mouse.up();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Target'&&e.style.fontWeight==='700'));
 assert.equal(await brush.getAttribute('aria-pressed'),'false');
 for(let i=0;i<3;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')].every(e=>!e.textContent.replace(/\u200b/g,'').trim()));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 await input.focus();await (await revealControl(page,'#writer-insert-table')).click();
 const grip=paper.locator('.writer-column-grip').first();await grip.waitFor({state:'visible'});
 const first=paper.locator('.writer-native-cell').first(),before=(await first.boundingBox()).width,rect=await grip.boundingBox();
 await page.mouse.move(rect.x+rect.width/2,rect.y+rect.height/2);await page.mouse.down();await page.mouse.move(rect.x+rect.width/2+18,rect.y+rect.height/2,{steps:5});await paper.locator('.writer-column-guide').waitFor({state:'visible'});await page.mouse.up();
 await page.waitForFunction(before=>{const cell=document.querySelector('#writer-native-page .writer-native-cell');return !!cell&&cell.getBoundingClientRect().width>before+8;},before);
 await page.locator('#undo').click();await page.waitForFunction(before=>{const cell=document.querySelector('#writer-native-page .writer-native-cell');return !!cell&&Math.abs(cell.getBoundingClientRect().width-before)<1;},before);
 await page.locator('#undo').click();await page.waitForFunction(()=>!!document.querySelector('#writer-native-page .writer-native-paragraph')&&!document.querySelector('#writer-native-page .writer-native-cell'));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 await input.focus();
}
export async function verifyM27Sheets(page){
 const address=page.locator('#sheets-address'),scroll=page.locator('#sheets-scroll'),handle=page.locator('#sheet-fill-handle');
 const go=async a=>{await address.fill(a);await address.press('Enter');};
 const tabs=page.locator('.sheet-tabs [role=tab]');await tabs.filter({hasText:'M17 Copy'}).click();
 await go('A2');await (await revealControl(page,'#sheet-hide-rows')).click();
 await page.waitForFunction(()=>!document.querySelector('[data-header-row="2"]'));
 await go('A1:A3');await (await revealControl(page,'#sheet-unhide-rows')).click();
 await page.waitForFunction(()=>!!document.querySelector('[data-header-row="2"]'));
 await go('B1');await (await revealControl(page,'#sheet-hide-columns')).click();
 await page.waitForFunction(()=>!document.querySelector('[data-header-column="2"]'));
 await go('A1:C1');await (await revealControl(page,'#sheet-unhide-columns')).click();
 await page.waitForFunction(()=>!!document.querySelector('[data-header-column="2"]'));
 // Make an ordinary, separate worksheet for an edge-driven auto-scroll fill.
 await page.locator('#sheet-add').click();const selected=page.locator('.sheet-tabs [role=tab][aria-selected=true]'),sheetName=await selected.textContent();
 await go('A1');await scroll.evaluate(node=>{const data=new DataTransfer();data.setData('text/plain','7');node.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));});
 await page.waitForFunction(()=>document.querySelector('[data-address=A1]')?.textContent==='7');
 await go('A1');await handle.waitFor({state:'visible'});
 const from=await handle.boundingBox(),box=await scroll.boundingBox(),start=await scroll.evaluate(e=>e.scrollTop);
 await page.mouse.move(from.x+from.width/2,from.y+from.height/2);await page.mouse.down();
 await page.mouse.move(from.x-10,box.y+box.height-13,{steps:8});
 await page.waitForFunction(start=>document.querySelector('#sheets-scroll').scrollTop>start+80,start);
 await page.mouse.up();
 await page.waitForFunction(()=>document.querySelector('#sheets-address')?.value.startsWith('A1:A'));
 const range=await address.inputValue(),end=Number(range.split(':')[1].slice(1));assert.ok(end>=6);
 await go('A'+end);await page.waitForFunction(end=>document.querySelector('[data-address="A'+end+'"]')?.textContent==='7',end);
 await page.locator('#undo').click();await go('A'+end);await page.waitForFunction(end=>document.querySelector('[data-address="A'+end+'"]')?.textContent==='',end);
 await page.locator('#redo').click();await go('A'+end);await page.waitForFunction(end=>document.querySelector('[data-address="A'+end+'"]')?.textContent==='7',end);
 await go('A1');const menu=page.locator('.office-context-menu');
 // Native scrolling changes offsets now and delivers scroll later. Open the
 // menu in the same task, then await that real event rather than sleeping.
 const queuedScroll=await scroll.evaluate(async node=>{
  const before=node.scrollTop;
  const scrolled=new Promise(resolve=>node.addEventListener('scroll',event=>resolve(event.isTrusted),{once:true}));
  node.scrollTop=before+24;
  if(node.scrollTop===before)throw new Error('Expected a real worksheet scroll');
  node.focus({preventScroll:true});
  node.dispatchEvent(new KeyboardEvent('keydown',{key:'F10',code:'F10',shiftKey:true,bubbles:true,cancelable:true}));
  const opened=document.querySelector('.office-context-menu'),visibleImmediately=!!opened&&opened.getBoundingClientRect().height>0;
  const trustedScroll=await scrolled;
  return {visibleImmediately,trustedScroll,visibleAfterScroll:!!opened?.isConnected&&opened.getBoundingClientRect().height>0};
 });
 assert.deepEqual(queuedScroll,{visibleImmediately:true,trustedScroll:true,visibleAfterScroll:true},'A queued navigation scroll must not dismiss the newly opened context menu');
 await menu.waitFor({state:'visible'});assert.equal(await menu.locator('.office-context-quick-command').count(),3);
 // A genuinely subsequent scroll still dismisses the open context menu.
 const subsequentScroll=await scroll.evaluate(async node=>{
  const opened=document.querySelector('.office-context-menu'),before=node.scrollTop;
  if(!opened)throw new Error('Expected the open context menu');
  const scrolled=new Promise(resolve=>node.addEventListener('scroll',event=>resolve(event.isTrusted),{once:true}));
  node.scrollTop=before+24;
  if(node.scrollTop===before)throw new Error('Expected a subsequent worksheet scroll');
  const trustedScroll=await scrolled;
  return {trustedScroll,menuConnected:opened.isConnected};
 });
 assert.deepEqual(subsequentScroll,{trustedScroll:true,menuConnected:false},'A subsequent scroll must dismiss the context menu');
 await menu.waitFor({state:'hidden'});
 await scroll.press('Shift+F10');await menu.waitFor({state:'visible'});
 await menu.locator('button:not(:disabled)').first().press('Escape');await menu.waitFor({state:'hidden'});
 await tabs.filter({hasText:'M17 Copy'}).click();
 return {sheetName,end};
}
export function verifySavedM27Sheets(document,expected){
 const sheet=document.sheets.find(s=>s.name===expected.sheetName);assert.ok(sheet);assert.deepEqual(sheet.cells[expected.end+':1'].value,{kind:'number',value:7});
}
export async function verifyM28Slides(page){
 const rows=page.locator('#slide-selection-pane [data-selection-shape]');
 await (await revealControl(page,'#slide-selection-toggle')).click();await rows.first().waitFor({state:'visible'});
 const before=await rows.evaluateAll(v=>v.map(e=>e.dataset.selectionShape)),id=before.at(-1);
 await rows.last().click();await rows.last().press('F2');const dialog=page.locator('#slide-rename-object-dialog');await dialog.waitFor({state:'visible'});
 await page.locator('#slide-object-name').fill('M28 named object');await page.locator('#slide-rename-object-apply').click();await dialog.waitFor({state:'hidden'});
 assert.equal(await rows.last().locator('.slide-selection-name').textContent(),'M28 named object');
 // Reorder only visible, ordinary siblings; restore order to preserve existing
 // source save fixture, while keeping the newly authored native object name.
 const src=await rows.last().boundingBox(),dst=await rows.nth(1).boundingBox();assert.ok(src&&dst);
 await page.mouse.move(src.x+src.width/2,src.y+src.height/2);await page.mouse.down();await page.mouse.move(dst.x+dst.width/2,dst.y+4,{steps:10});await page.mouse.move(dst.x+dst.width/2,dst.y+5);await page.mouse.up();
 await page.waitForFunction(id=>document.querySelectorAll('#slide-selection-pane [data-selection-shape]')[1]?.dataset.selectionShape===id,id);
 assert.deepEqual(await rows.evaluateAll(v=>v.map(e=>e.dataset.selectionShape)),[before[0],id,before[1],before[2]]);
 await page.locator('#undo').click();assert.deepEqual(await rows.evaluateAll(v=>v.map(e=>e.dataset.selectionShape)),before);
 assert.equal(await rows.last().locator('.slide-selection-name').textContent(),'M28 named object');
}
export function verifySavedM28Slides(document){assert.equal(document.slides[1].shapes[0].name,'M28 named object');}
