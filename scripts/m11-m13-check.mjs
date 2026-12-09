// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';

export async function verifyCommandSearch(page,target,query){
 await page.locator('#ribbon-command-search').click();
 await page.locator('#ribbon-command-dialog').waitFor({state:'visible'});
 await page.locator('#ribbon-command-query').fill(query);
 const result=page.locator('.office-command-result[data-command-target="'+target+'"]');
 await result.waitFor({state:'visible'});
 await result.click();
 await page.locator('#ribbon-command-dialog').waitFor({state:'hidden'});
}
export async function verifyM11Statistics(page){
 const box=page.locator('#sheets-address');
 await box.fill('B1:B4');await box.press('Enter');
 // The M9 fixture ends with a native filter excluding West. Numeric
 // statistics must include the two visible East amounts, 20 and 10.
 await verifyCommandSearch(page,'sheet-statistics-open','statistics');
 const dialog=page.locator('#sheet-statistics-dialog');await dialog.waitFor({state:'visible'});
 assert.equal(await dialog.locator('[data-statistic=numericCount]').textContent(),'2');
 assert.equal(await dialog.locator('[data-statistic=sum]').textContent(),'30');
 assert.equal(await dialog.locator('[data-statistic=mean]').textContent(),'15');
 await page.locator('#sheet-statistics-close').click();
}
export async function verifyM12Slides(page){
 const layout=await revealControl(page,'#slide-layout-preset');
 await layout.selectOption('two-column');
 await page.waitForFunction(()=>document.querySelector('#slides-workspace')?.textContent?.includes('Second column'));
 await verifyCommandSearch(page,'slide-transition-kind','transitions');
 const transition=page.locator('#slide-transition-kind');assert.equal(await transition.isVisible(),true);
 await transition.selectOption('wipe');
 await page.locator('#slide-transition-direction').selectOption('r');
 await page.locator('#slide-transition-speed').selectOption('slow');
 await page.locator('#slide-transition-all').click();
 await (await revealControl(page,'#slide-present')).click();
 const dialog=page.locator('dialog.slides-presentation');await dialog.waitFor({state:'visible'});
 await dialog.press('Home');await dialog.press('End');
 assert.equal(await dialog.locator('.slides-transition-screen').getAttribute('data-transition'),'wipe');
 await dialog.waitFor({state:'visible'});
 await dialog.press('Escape');await dialog.waitFor({state:'hidden'});
}
