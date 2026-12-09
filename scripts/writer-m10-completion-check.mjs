// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';

/** Exercises actual mounted page, outline and layout controls, not model hooks. */
export async function verifyWriterM10Completion(page){
 const editor=page.locator('#writer-page-input'),headings=page.locator('#writer-outline-list [data-heading-id]');
 await editor.focus();await editor.press('Control+a');
 await (await revealControl(page,'#writer-heading-level')).selectOption('0');
 await page.locator('#writer-outline-toggle').click();
 await headings.first().waitFor({state:'visible'});
 assert.equal(await headings.count(),2);
 assert.equal(await headings.first().textContent(),'BETA KEEP BETA');
 await headings.last().click();
 assert.equal(await headings.last().getAttribute('aria-current'),'true');
 await (await revealControl(page,'#writer-heading-level')).selectOption('9');
 await page.waitForFunction(()=>document.querySelectorAll('#writer-outline-list [data-heading-id]').length===1);
 await (await revealControl(page,'#writer-section-break')).click();
 await page.waitForFunction(()=>Number(document.querySelector('.writer-native-workspace')?.dataset.pages)>=2);
 const jump=async n=>{await page.locator('#writer-go-page').fill(String(n));await page.locator('#writer-go-page-apply').click();assert.equal(await page.locator('#writer-go-page').inputValue(),String(n));};
 await jump(1);
 assert.ok((await page.locator('#writer-native-page').textContent()).includes('BETA KEEP BETA'));
 await (await revealControl(page,'#writer-margin-preset')).selectOption('narrow');
 await page.locator('#writer-all-sections').check();
 await page.locator('#writer-apply-page').click();
 await page.locator('#writer-page-input').waitFor();
 await jump(1);await editor.focus();await editor.press('Control+a');
 await (await revealControl(page,'#writer-font-grow')).click();
 await (await revealControl(page,'#writer-highlight')).selectOption('yellow');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.style.backgroundColor==='rgb(255, 255, 0)'));
 await (await revealControl(page,'#writer-custom-spacing-mode')).selectOption('minimum');
 await page.locator('#writer-custom-spacing-value').fill('28');
 await page.locator('#writer-custom-spacing-apply').click();
 assert.equal(await page.locator('#writer-custom-spacing-mode').inputValue(),'minimum');
 await jump(2);
 await (await revealControl(page,'#writer-insert-table')).click();
 await page.locator('#writer-native-page .writer-native-cell').first().waitFor();
 const width=await revealControl(page,'#writer-table-total-width');await width.fill('300');await width.press('Tab');
 await page.locator('#writer-native-page .writer-native-cell').first().waitFor();
 await (await revealControl(page,'#writer-table-distribute')).click();
 await (await revealControl(page,'#writer-table-padding')).click();
 await page.locator('#writer-table-padding-dialog').waitFor({state:'visible'});
 await page.locator('#writer-padding-left').fill('8');await page.locator('#writer-padding-right').fill('8');
 await page.locator('#writer-padding-apply').click();
 await page.locator('#writer-table-padding-dialog').waitFor({state:'hidden'});
 assert.equal(await page.locator('#writer-table-total-width').inputValue(),'300');
}
