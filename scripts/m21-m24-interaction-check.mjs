// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
import {parseFormula} from '@office-ex/sheets';
const menu=page=>page.locator('.office-context-menu');
const command=(page,id)=>menu(page).locator('[data-command="'+id+'"]');
export async function verifyM21Writer(page){
 const input=page.locator('#writer-page-input'),paper=page.locator('#writer-native-page'),cells=paper.locator('.writer-native-cell');
 await input.focus();assert.equal(await page.locator('#undo').isEnabled(),false);
 await input.press('Shift+F10');await menu(page).waitFor({state:'visible'});
 await command(page,'writer-insert-table').click();await menu(page).waitFor({state:'hidden'});
 await page.waitForFunction(()=>document.querySelectorAll('#writer-native-page .writer-native-cell').length===4);
 // Invoke the actual context menu from the visible first table cell.
 const cell=await cells.first().boundingBox(),p=await paper.boundingBox();
 assert.ok(cell&&p);
 await paper.click({button:'right',position:{x:cell.x-p.x+cell.width/2,y:cell.y-p.y+cell.height/2}});
 await menu(page).waitFor({state:'visible'});await command(page,'writer-table-row-above').click();
 await page.waitForFunction(()=>document.querySelectorAll('#writer-native-page .writer-native-cell').length===6);
 await input.focus();await input.press('Shift+F10');await menu(page).waitFor({state:'visible'});
 await command(page,'writer-table-column-left').click();
 await page.waitForFunction(()=>document.querySelectorAll('#writer-native-page .writer-native-cell').length===9);
 // Inserted top-left cell; Tab through every remaining cell and append one row.
 await input.focus();for(let i=0;i<9;i++)await input.press('Tab');
 await page.waitForFunction(()=>document.querySelectorAll('#writer-native-page .writer-native-cell').length===12);
 for(let i=0;i<4;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>document.querySelector('#writer-native-page')&&!document.querySelector('#writer-native-page .writer-native-cell'));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 await input.focus();
}
export async function verifyM22Sheets(page){
 const address=page.locator('#sheets-address'),scroll=page.locator('#sheets-scroll'),handle=page.locator('#sheet-fill-handle'),cell=a=>page.locator('[data-address="'+a+'"]');
 const go=async a=>{await address.fill(a);await address.press('Enter');};
 await page.locator('.sheet-tabs [role=tab]').filter({hasText:'M17 Copy'}).click();
 await go('E1');await scroll.evaluate(node=>{
  const data=new DataTransfer();data.setData('text/plain','2\t=E1*2\n5');node.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));
 });
 await page.waitForFunction(()=>document.querySelector('[data-address=F1]')?.textContent==='4');
 async function drag(seed,to){
  await go(seed);await handle.waitFor({state:'visible'});
  const from=await handle.boundingBox(),dest=await cell(to).boundingBox();assert.ok(from&&dest);
  await page.mouse.move(from.x+from.width/2,from.y+from.height/2);await page.mouse.down();
  await page.mouse.move(dest.x+dest.width/2,dest.y+dest.height/2,{steps:8});
  await page.locator('.sheet-fill-outline').waitFor({state:'visible'});
  await page.mouse.up();
 }
 await drag('E1:E2','E4');await page.waitForFunction(()=>document.querySelector('[data-address=E4]')?.textContent==='11');
 await drag('F1','F4');await page.waitForFunction(()=>document.querySelector('[data-address=F4]')?.textContent==='22');
 await go('F4');assert.deepEqual(parseFormula(await page.locator('#sheets-formula').inputValue()),parseFormula('=E4*2'));
 await cell('F4').click({button:'right'});await menu(page).waitFor({state:'visible'});
 await command(page,'sheet-bold').click();await page.waitForFunction(()=>getComputedStyle(document.querySelector('[data-address=F4]')).fontWeight==='700');
 await go('F4');await scroll.press('Shift+F10');await menu(page).waitFor({state:'visible'});await menu(page).locator('button:not(:disabled)').first().press('Escape');await menu(page).waitFor({state:'hidden'});
 // Exercise a row header context without deleting fixture data.
 const header=scroll.locator('[data-header-row="4"]');await header.click({button:'right'});await menu(page).waitFor({state:'visible'});
 assert.equal(await command(page,'sheet-insert-rows').count(),1);assert.equal(await command(page,'sheet-insert-columns').count(),0);
 await menu(page).locator('button:not(:disabled)').first().press('Escape');
 await go('A1');
}
export async function verifyM23Slides(page){
 await (await revealControl(page,'#slide-selection-toggle')).click();
 const pane=page.locator('#slide-selection-pane'),rows=pane.locator('[data-selection-shape]');
 await pane.waitFor({state:'visible'});assert.equal(await rows.count(),4);
 const selected=rows.last(),id=await selected.getAttribute('data-selection-shape');await selected.click();
 const shape=page.locator('#slide-canvas [data-shape-id="'+id+'"]'),stage=page.locator('.slides-stage');
 const original=await shape.evaluate(e=>e.getAttribute('style'));await page.locator('#slide-lock-object').click();
 assert.equal(await selected.getAttribute('data-locked'),'true');assert.equal(await page.locator('#slide-unlock-object').isEnabled(),true);
 assert.equal(await page.locator('.slides-selection-box .slides-handle').count(),0);
 await stage.focus();await stage.press('ArrowRight');await stage.press('Delete');assert.equal(await shape.count(),1);assert.equal(await shape.evaluate(e=>e.getAttribute('style')),original);
 await page.locator('#slide-unlock-object').click();assert.equal(await selected.getAttribute('data-locked'),'false');
 assert.ok(await page.locator('.slides-selection-box .slides-handle').count()>0);
 await stage.focus();await stage.press('ArrowRight');assert.notEqual(await shape.evaluate(e=>e.getAttribute('style')),original);await page.locator('#undo').click();
 // Snap controls are view state. The pure geometry tests verify exact alignment.
 const guides=await revealControl(page,'#slide-snap-guides'),grid=page.locator('#slide-snap-grid');
 assert.equal(await guides.getAttribute('aria-pressed'),'true');await guides.click();assert.equal(await guides.getAttribute('aria-pressed'),'false');await guides.click();
 await grid.click();assert.equal(await grid.getAttribute('aria-pressed'),'true');await grid.click();assert.equal(await grid.getAttribute('aria-pressed'),'false');
 await stage.focus();await stage.press('Shift+F10');await menu(page).waitFor({state:'visible'});await menu(page).locator('button:not(:disabled)').first().press('Escape');await menu(page).waitFor({state:'hidden'});
}
export function verifySavedM22Sheets(document){
 const sheet=document.sheets.find(s=>s.name==='M17 Copy');
 assert.deepEqual(sheet.cells['4:5'].value,{kind:'number',value:11});assert.equal(sheet.cells['4:6'].value.kind,'formula');assert.deepEqual(parseFormula(sheet.cells['4:6'].value.source),parseFormula('=E4*2'));assert.equal(sheet.cells['4:6'].style?.bold,true);
}
