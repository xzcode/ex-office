// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
import {parseFormula} from '@office-ex/sheets';

export async function verifyM25Sheets(page){
 const address=page.locator('#sheets-address'),scroll=page.locator('#sheets-scroll'),handle=page.locator('#sheet-fill-handle'),cell=a=>page.locator('[data-address="'+a+'"]');
 const go=async a=>{await address.fill(a);await address.press('Enter');};
 const paste=async(a,tsv)=>{await go(a);await scroll.evaluate((node,text)=>{const data=new DataTransfer();data.setData('text/plain',text);node.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));},tsv);};
 async function drag(seed,to){
  await go(seed);await handle.waitFor({state:'visible'});const from=await handle.boundingBox(),dest=await cell(to).boundingBox();assert.ok(from&&dest);
  await page.mouse.move(from.x+from.width/2,from.y+from.height/2);await page.mouse.down();
  await page.mouse.move(dest.x+dest.width/2,dest.y+dest.height/2,{steps:8});await page.locator('.sheet-fill-outline').waitFor({state:'visible'});await page.mouse.up();
 }
 await page.locator('.sheet-tabs [role=tab]').filter({hasText:'M17 Copy'}).click();
 // Use a blank lower block so prior integration fixture is preserved.
 await paste('E7','10\t=E7*2\n13');
 await page.waitForFunction(()=>document.querySelector('[data-address=F7]')?.textContent==='20');
 await drag('E7:E8','E5');await page.waitForFunction(()=>document.querySelector('[data-address=E5]')?.textContent==='4');
 assert.equal(await cell('E6').textContent(),'7');
 await drag('F7','F5');await page.waitForFunction(()=>document.querySelector('[data-address=F5]')?.textContent==='8');
 await go('F5');assert.deepEqual(parseFormula(await page.locator('#sheets-formula').inputValue()),parseFormula('=E5*2'));
 // Leftward series expansion across empty destination cells.
 await paste('E10','20\t25');
 await page.waitForFunction(()=>document.querySelector('[data-address=F10]')?.textContent==='25');
 await drag('E10:F10','C10');await page.waitForFunction(()=>document.querySelector('[data-address=C10]')?.textContent==='10');
 assert.equal(await cell('D10').textContent(),'15');
 // Overwrite dialog: cancel leaves both values and history untouched; confirm
 // changes the destination in one transaction, then undo/redo the exact fill.
 await go('E5');assert.equal(await cell('E6').textContent(),'7');
 await drag('E5','E6');
 const dialog=page.locator('#sheet-fill-overwrite-dialog');await dialog.waitFor({state:'visible'});
 // Closing a dialog hides it synchronously but dispatches close later. A
 // queued focus restoration must not steal a subsequent address-field focus.
 const cancelFocus=await page.evaluate(async()=>{
  const dialog=document.querySelector('#sheet-fill-overwrite-dialog'),cancel=document.querySelector('#sheet-fill-overwrite-cancel'),address=document.querySelector('#sheets-address');
  if(!(dialog instanceof HTMLDialogElement)||!(cancel instanceof HTMLButtonElement)||!(address instanceof HTMLInputElement))throw new Error('Expected live fill-overwrite dialog and address input');
  const closed=new Promise(resolve=>dialog.addEventListener('close',resolve,{once:true}));
  cancel.click();address.focus({preventScroll:true});
  const immediate=document.activeElement?.id;
  await closed;
  return {immediate,afterClose:document.activeElement?.id,dialogConnected:dialog.isConnected};
 });
 assert.deepEqual(cancelFocus,{immediate:'sheets-address',afterClose:'sheets-address',dialogConnected:false},'Dialog close must preserve the user’s subsequent focus');
 await dialog.waitFor({state:'hidden'});
 assert.equal(await cell('E6').textContent(),'7');
 await drag('E5','E6');await dialog.waitFor({state:'visible'});
 await page.locator('#sheet-fill-overwrite-confirm').click();await dialog.waitFor({state:'hidden'});
 await page.waitForFunction(()=>document.querySelector('[data-address=E6]')?.textContent==='4');
 await page.locator('#undo').click();await page.waitForFunction(()=>document.querySelector('[data-address=E6]')?.textContent==='7');
 await page.locator('#redo').click();await page.waitForFunction(()=>document.querySelector('[data-address=E6]')?.textContent==='4');
 await go('A1');
}
export function verifySavedM25Sheets(document){
 const sheet=document.sheets.find(s=>s.name==='M17 Copy');
 assert.deepEqual(sheet.cells['5:5'].value,{kind:'number',value:4});
 assert.equal(sheet.cells['5:6'].value.kind,'formula');assert.deepEqual(parseFormula(sheet.cells['5:6'].value.source),parseFormula('=E5*2'));
 assert.deepEqual(sheet.cells['10:3'].value,{kind:'number',value:10});assert.deepEqual(sheet.cells['6:5'].value,{kind:'number',value:4});
}
export async function verifyM25Slides(page){
 const thumbs=page.locator('.slides-thumbnail[data-slide-id]');
 // Keep the M18 middle-slide fixture and test its native object visibility.
 await thumbs.nth(1).click();
 await (await revealControl(page,'#slide-selection-toggle')).click();
 const pane=page.locator('#slide-selection-pane'),rows=pane.locator('[data-selection-shape]');
 assert.equal(await rows.count(),4);
 const row=rows.first(),id=await row.getAttribute('data-selection-shape');
 const canvas=page.locator('#slide-canvas [data-shape-id="'+id+'"]');
 await row.click();await page.locator('#slide-hide-object').click();
 await page.waitForFunction(id=>document.querySelector('#slide-selection-pane [data-selection-shape="'+id+'"]')?.dataset.hidden==='true',id);
 assert.equal(await canvas.count(),1);assert.equal(await canvas.isVisible(),false);
 assert.equal(await page.locator('.slides-selection-box .slides-handle').count(),0);
 assert.equal(await page.locator('#slide-show-object').isEnabled(),true);
 await page.locator('#slide-show-object').click();assert.equal(await canvas.isVisible(),true);
 await page.locator('#undo').click();assert.equal(await canvas.isVisible(),false);
 await page.locator('#redo').click();assert.equal(await canvas.isVisible(),true);
 await row.click();await page.locator('#slide-hide-object').click();
 // Keep native hidden-object flag in saved fixture. Existing slide-level
 // hidden flag must not be changed.
 assert.equal(await rows.count(),4);assert.equal(await canvas.isVisible(),false);
 return {hiddenIndex:1,shapeIndex:3};
}
export function verifySavedM25Slides(document,expected){
 assert.equal(document.slides[expected.hiddenIndex].shapes[expected.shapeIndex].hidden,true);
 assert.equal(document.slides[expected.hiddenIndex].shapes.length,4);
}
