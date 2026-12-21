// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
/** Runs on the actual page editor after the existing M9 Writer workflow. */
export async function verifyWriterEverydayFormatting(page){
 const editor=page.locator('#writer-page-input'),paper=page.locator('#writer-native-page');
 await editor.waitFor();await editor.focus();await editor.press('Control+a');
 await (await revealControl(page,'#writer-change-case')).selectOption('upper');
 await page.waitForFunction(()=>document.querySelector('#writer-native-page')?.textContent?.includes('BETA KEEP BETA'));
 await (await revealControl(page,'#writer-line-spacing')).selectOption('360');
 await (await revealControl(page,'#writer-align-justify')).click();
 assert.equal(await page.locator('#writer-line-spacing').inputValue(),'360');
 await (await revealControl(page,'#writer-strike')).click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>getComputedStyle(e).textDecorationLine.includes('line-through')));
 await (await revealControl(page,'#writer-shading-apply')).click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.style.backgroundColor==='rgb(255, 242, 168)'));
 await (await revealControl(page,'#writer-clear-character')).click();
 await page.waitForFunction(()=>![...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>getComputedStyle(e).textDecorationLine.includes('line-through')||e.style.backgroundColor==='rgb(255, 242, 168)'));
 assert.equal(await page.locator('#writer-line-spacing').inputValue(),'360');
 await page.locator('#writer-word-count-status').click();
 await page.locator('#writer-word-count-dialog').waitFor({state:'visible'});
 assert.equal(await page.locator('#writer-word-count-dialog [data-statistic=words]').textContent(),'4');
 await page.locator('#writer-word-count-close').click();
 await page.locator('#writer-word-count-dialog').waitFor({state:'hidden'});
}
