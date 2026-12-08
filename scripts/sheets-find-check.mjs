// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';

/** Exercise actual worksheet dialogs, sparse navigation and one undo entry. */
export async function verifySheetsFindReplace(page){
 const cell=address=>page.locator('[data-address="'+address+'"]');
 const input=async(address,text)=>{
  const a=page.locator('#sheets-address');await a.fill(address);await a.press('Enter');
  const f=page.locator('#sheets-formula');await f.fill(text);await f.press('Enter');
 };
 await page.waitForSelector('#sheets-scroll [role=gridcell]');
 await input('A1',"'Alpha north");await input('B1','12');await input('C1','=B1+12');
 await page.waitForFunction(()=>document.querySelector('[data-address=C1]')?.textContent==='24');
 const originalId=await page.locator('.sheet-tabs [role=tab][aria-selected=true]').getAttribute('data-sheet-id');
 await page.locator('#sheet-add').click();await input('A1',"'alpha south");
 const secondId=await page.locator('.sheet-tabs [role=tab][aria-selected=true]').getAttribute('data-sheet-id');
 assert.notEqual(originalId,secondId);
 const active=()=>page.locator('.sheet-tabs [role=tab][aria-selected=true]').getAttribute('data-sheet-id');
 await page.locator('#sheets-scroll').press('Control+f');
 const dialog=page.locator('#sheet-find-dialog');await dialog.waitFor({state:'visible'});
 await page.locator('#sheet-find-scope').selectOption('workbook');
 await page.locator('#sheet-find-query').fill('alpha');await page.locator('#sheet-find-all').click();
 assert.equal(await page.locator('.sheet-find-hit').count(),2);
 await page.locator('.sheet-find-hit').first().click();
 await dialog.waitFor({state:'visible'});assert.equal(await active(),originalId);
 assert.equal(await page.locator('#sheets-address').inputValue(),'A1');
 await page.locator('#sheet-find-case').check();await page.locator('#sheet-find-all').click();
 assert.equal(await page.locator('.sheet-find-hit').count(),1);
 await page.locator('#sheet-find-case').uncheck();await page.locator('#sheet-find-whole').check();await page.locator('#sheet-find-all').click();
 assert.equal(await page.locator('.sheet-find-hit').count(),0);
 await page.locator('#sheet-find-whole').uncheck();await page.locator('#sheet-find-all').click();
 await page.locator('#sheet-find-replacement').fill('Beta');await page.locator('#sheet-find-replace-all').click();
 await dialog.waitFor({state:'visible'});await page.waitForFunction(()=>document.querySelector('#sheet-find-status')?.textContent?.includes('2'));
 await page.locator('#sheet-find-close').click();
 assert.equal(await cell('A1').textContent(),'Beta north');
 await page.locator('.sheet-tabs [data-sheet-id="'+secondId+'"]').click();
 assert.equal(await cell('A1').textContent(),'Beta south');
 await page.locator('#undo').click();assert.equal(await cell('A1').textContent(),'alpha south');
 await page.locator('.sheet-tabs [data-sheet-id="'+originalId+'"]').click();
 assert.equal(await cell('A1').textContent(),'Alpha north');
 await page.locator('#redo').click();assert.equal(await cell('A1').textContent(),'Beta north');
 await page.locator('#sheets-scroll').press('Control+h');
 await dialog.waitFor({state:'visible'});
 await page.locator('#sheet-find-query').fill('12');await page.locator('#sheet-find-all').click();
 assert.equal(await page.locator('.sheet-find-hit').count(),2);
 await page.locator('#sheet-find-replacement').fill('20');await page.locator('#sheet-find-replace-all').click();
 await dialog.waitFor({state:'visible'});await page.locator('#sheet-find-close').click();
 assert.equal(await cell('B1').textContent(),'20');
 await page.waitForFunction(()=>document.querySelector('[data-address=C1]')?.textContent==='32');
}
