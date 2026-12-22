// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';

export async function verifyM20Writer(page){
 const input=page.locator('#writer-page-input');
 await input.waitFor({state:'visible'});await input.focus();
 assert.equal(await page.locator('#undo').isEnabled(),false);
 await page.keyboard.insertText('Source Target');
 await input.press('Home');for(let i=0;i<6;i++)await input.press('Shift+ArrowRight');
 await (await revealControl(page,'#writer-bold')).click();
 const size=await revealControl(page,'#writer-font-size');await size.fill('18');await size.press('Tab');
 const copy=await revealControl(page,'#writer-copy-format');assert.ok(await copy.isEnabled());
 const before=await page.locator('#document-status').textContent();await copy.click();assert.equal(await page.locator('#document-status').textContent(),before);
 await input.focus();await input.press('Home');for(let i=0;i<7;i++)await input.press('ArrowRight');for(let i=0;i<6;i++)await input.press('Shift+ArrowRight');
 const apply=await revealControl(page,'#writer-paste-format');assert.ok(await apply.isEnabled());await apply.click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Target'&&e.style.fontWeight==='700'&&Math.abs(parseFloat(e.style.fontSize)-24)<.01));
 for(let i=0;i<4;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>{const p=[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')];return p.length>0&&p.every(e=>!e.textContent.replace(/\u200b/g,'').trim());});
 assert.equal(await page.locator('#undo').isEnabled(),false);
 await input.focus();
}

export async function verifyM20Sheets(page){
 const address=page.locator('#sheets-address'),scroll=page.locator('#sheets-scroll'),editor=page.locator('#sheets-cell-editor');
 const go=async a=>{await address.fill(a);await address.press('Enter');};
 await page.locator('.sheet-tabs [role=tab]').filter({hasText:'M17 Copy'}).click();
 await go('A5');await (await revealControl(page,'#sheet-autosum')).click();
 await editor.waitFor({state:'visible'});assert.equal(await editor.inputValue(),'=SUM(A1:A4)');
 await page.waitForFunction(()=>[...document.querySelectorAll('.sheet-autosum-reference')].map(e=>e.dataset.address).join(',')==='A1,A2,A3,A4');
 await editor.press('Escape');assert.equal(await editor.isVisible(),false);assert.equal(await page.locator('.sheet-autosum-reference').count(),0);
 assert.equal(await page.locator('[data-address=A5]').textContent(),'');
 await scroll.focus();await scroll.press('Alt+Equal');await editor.waitFor({state:'visible'});assert.equal(await editor.inputValue(),'=SUM(A1:A4)');
 await editor.press('Enter');await page.waitForFunction(()=>document.querySelector('[data-address=A5]')?.textContent==='20');
 await go('A5');assert.equal(await page.locator('#sheets-formula').inputValue(),'=SUM(A1:A4)');
 await page.locator('#undo').click();await page.waitForFunction(()=>document.querySelector('[data-address=A5]')?.textContent==='');
 await page.locator('#redo').click();await page.waitForFunction(()=>document.querySelector('[data-address=A5]')?.textContent==='20');
}

export async function verifyM20Slides(page){
 const thumbs=page.locator('.slides-thumbnail[data-slide-id]');
 await thumbs.nth(1).click();
 await (await revealControl(page,'#slide-selection-toggle')).click();
 const pane=page.locator('#slide-selection-pane'),list=pane.locator('[data-selection-shape]');
 await pane.waitFor({state:'visible'});assert.equal(await list.count(),4);
 const ids=()=>list.evaluateAll(rows=>rows.map(e=>e.dataset.selectionShape));
 const before=await ids();
 const canvas=await page.locator('#slide-canvas [data-shape-id]').evaluateAll(rows=>rows.map(e=>e.dataset.shapeId));
 assert.deepEqual(before,canvas.slice().reverse(),'Selection pane follows the front-to-back stacking order');
 await list.last().click();assert.equal(await list.last().getAttribute('aria-pressed'),'true');
 assert.equal(await page.locator('#slide-selection-pane').isVisible(),true);
 await list.first().click({modifiers:[process.platform==='darwin'?'Meta':'Control']});assert.equal(await list.filter({has:page.locator('small')}).count()>=1,true);
 assert.equal(await pane.locator('[data-selection-shape][aria-pressed=true]').count(),2);
 await list.last().click();await page.locator('#slide-selection-forward').click();
 const changed=await ids();assert.deepEqual(changed,[before[0],before[1],before[3],before[2]]);
 await page.locator('#undo').click();await page.waitForFunction(()=>document.querySelectorAll('#slide-selection-pane [data-selection-shape]').length===4);
 assert.deepEqual(await ids(),before);
 // Keyboard moves list focus without nudging selected object geometry.
 await list.first().focus();await list.first().press('ArrowDown');
 assert.equal(await list.nth(1).evaluate(el=>el===document.activeElement),true);
}
export function verifySavedM20Sheets(document){
 const copied=document.sheets.find(s=>s.name==='M17 Copy');
 assert.deepEqual(copied.cells['5:1'].value,{kind:'formula',source:'=SUM(A1:A4)'});
}
