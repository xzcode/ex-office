// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';

export async function verifySheetsDataOperations(page){
 const cell=address=>page.locator('[data-address="'+address+'"]');
 const address=async(value)=>{const box=page.locator('#sheets-address');await box.fill(value);await box.press('Enter');};
 await page.locator('#sheet-add').click();
 await address('A1');
 await page.locator('#sheets-scroll').evaluate(scroll=>{
  const data=new DataTransfer();
  data.setData('text/plain','Region\tAmount\tTotal\nEast\t10\t=B2*2\nWest\t30\t=B3*2\nEast\t20\t=B4*2');
  scroll.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));
 });
 await page.waitForFunction(()=>document.querySelector('[data-address=C4]')?.textContent==='40');
 await address('A1');
 await (await revealControl(page,'#sheet-data-region')).click();
 assert.equal(await page.locator('#sheets-address').inputValue(),'A1:C4');
 await (await revealControl(page,'#sheet-sort-open')).click();
 await page.locator('#sheet-data-dialog').waitFor({state:'visible'});
 await page.locator('#sheet-data-column-0').fill('B');await page.locator('#sheet-data-operator-0').selectOption('desc');
 await page.locator('#sheet-data-apply').click();
 await page.locator('#sheet-data-dialog').waitFor({state:'hidden'});
 await page.waitForFunction(()=>document.querySelector('[data-address=C2]')?.textContent==='60');
 assert.equal(await cell('A1').textContent(),'Region');
 assert.equal(await cell('A2').textContent(),'West');
 assert.equal(await cell('B2').textContent(),'30');
 assert.equal(await cell('B3').textContent(),'20');
 await page.locator('#undo').click();assert.equal(await cell('B2').textContent(),'10');
 await page.locator('#redo').click();assert.equal(await cell('B2').textContent(),'30');
 await address('A1:C4');
 await (await revealControl(page,'#sheet-filter-open')).click();
 await page.locator('#sheet-data-dialog').waitFor({state:'visible'});
 await page.locator('#sheet-data-column-0').fill('A');await page.locator('#sheet-data-operator-0').selectOption('equal');await page.locator('#sheet-data-value-0').fill('East');
 await page.locator('#sheet-data-add-level').click();
 await page.locator('#sheet-data-column-1').fill('B');await page.locator('#sheet-data-operator-1').selectOption('greater');await page.locator('#sheet-data-value-1').fill('15');
 await page.locator('#sheet-data-apply').click();await page.locator('#sheet-data-dialog').waitFor({state:'hidden'});
 await page.locator('#sheet-filter-status').waitFor({state:'visible'});
 assert.equal(await cell('A2').count(),0);assert.equal(await cell('A4').count(),0);assert.equal(await cell('A3').textContent(),'East');
 assert.equal(await cell('B3').textContent(),'20');
 await address('A1');await page.locator('#sheets-scroll').press('ArrowDown');assert.equal(await page.locator('#sheets-address').inputValue(),'A3');
 await address('A1:C3');
 const copied=await page.locator('#sheets-scroll').evaluate(scroll=>{const data=new DataTransfer();scroll.dispatchEvent(new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true}));return data.getData('text/plain');});
 assert.match(copied,/East\t20/);assert.doesNotMatch(copied,/West/);
 await page.locator('#sheets-scroll').press('Control+f');
 await page.locator('#sheet-find-dialog').waitFor({state:'visible'});
 await page.locator('#sheet-find-scope').selectOption('sheet');await page.locator('#sheet-find-query').fill('East');
 await page.locator('#sheet-find-all').click();assert.equal(await page.locator('.sheet-find-hit').count(),1);
 await page.locator('#sheet-find-close').click();
 await page.locator('#sheet-filter-clear-status').click();
 await cell('A2').waitFor();assert.equal(await cell('A2').textContent(),'West');assert.equal(await cell('B4').textContent(),'10');
 assert.equal(await page.locator('#sheet-filter-status').count(),0);
}
