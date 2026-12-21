// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
/** Exercise a fresh editable DOCX before the earlier Writer workflows.
 * Undo every inserted run to restore the pristine test document. */
export async function verifyWriterM16Basics(page){
 const input=page.locator('#writer-page-input'),paper=page.locator('#writer-native-page');
 await input.waitFor({state:'visible'});await input.focus();
 const before=await page.locator('#document-status').textContent();
 const bold=await revealControl(page,'#writer-bold');
 assert.ok(await bold.isEnabled(),'Bold must be available at a collapsed caret');
 await bold.click();assert.equal(await bold.getAttribute('aria-pressed'),'true');
 const size=await revealControl(page,'#writer-font-size');
 await size.fill('18');await size.press('Tab');
 assert.equal(await page.locator('#document-status').textContent(),before,'Staging formatting must not mutate the document');
 await input.focus();await page.keyboard.insertText('M16');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='M16'&&e.style.fontWeight==='700'&&parseFloat(e.style.fontSize)===24));
 await bold.click();assert.equal(await bold.getAttribute('aria-pressed'),'false');
 const superButton=await revealControl(page,'#writer-superscript');await superButton.click();
 assert.equal(await superButton.getAttribute('aria-pressed'),'true');
 await page.keyboard.insertText('2');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='2'&&parseFloat(e.style.top)<0&&parseFloat(e.style.fontSize)<24));
 const subButton=await revealControl(page,'#writer-subscript');await subButton.click();
 assert.equal(await superButton.getAttribute('aria-pressed'),'false');assert.equal(await subButton.getAttribute('aria-pressed'),'true');
 await page.keyboard.insertText('3');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='3'&&parseFloat(e.style.top)>0));
 await subButton.click();await page.keyboard.insertText('normal');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='normal'&&!e.style.top&&parseFloat(e.style.fontSize)===24));
 // Four actual insertions, no history entries for toolbar choices.
 for(let i=0;i<4;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')].every(e=>!e.textContent.replace(/\u200b/g,'').trim()));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 // M16.2: choosing an underline variant stages only the next input.
 const underline=await revealControl(page,'#writer-underline-style');
 const status=await page.locator('#document-status').textContent();
 await underline.selectOption('double');
 assert.equal(await page.locator('#document-status').textContent(),status);
 await input.focus();await page.keyboard.insertText('Double');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Double'&&e.style.textDecorationLine==='underline'&&e.style.textDecorationStyle==='double'));
 await underline.selectOption('wave');await input.focus();await page.keyboard.insertText('Wave');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Wave'&&e.style.textDecorationStyle==='wavy'));
 await underline.selectOption('none');await input.focus();await page.keyboard.insertText('Plain');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Plain'&&e.style.textDecorationLine==='none'));
 for(let i=0;i<3;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')].every(e=>!e.textContent.replace(/\u200b/g,'').trim()));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 await input.focus();
}
