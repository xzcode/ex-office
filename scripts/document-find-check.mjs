// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
const dialog=page=>page.locator('#document-find-dialog');
async function search(page,text,count){
 await page.locator('#document-find-query').fill(text);
 await page.locator('#document-find-all').click();
 assert.equal(await page.locator('.document-find-hit').count(),count);
}
export async function verifyWriterFind(page){
 await page.locator('#writer-page-input').waitFor();
 await page.locator('#writer-page-input').focus();
 await page.keyboard.insertText('Alpha keep Alpha');
 await page.keyboard.press('Enter');
 await page.keyboard.insertText('Alpha');
 await (await revealControl(page,'#writer-find-open')).click();
 await dialog(page).waitFor({state:'visible'});
 await search(page,'Alpha',3);
 await page.locator('#document-find-next').click();
 await page.locator('#document-find-replacement').fill('Beta');
 await page.locator('#document-find-replace-all').click();
 await dialog(page).waitFor({state:'visible'});
 await search(page,'Beta',3);
 await page.locator('#document-find-close').click();
 await page.locator('#undo').click();
 await (await revealControl(page,'#writer-find-open')).click();
 await dialog(page).waitFor({state:'visible'});
 await search(page,'Alpha',3);
 await page.locator('#document-find-close').click();
 await page.locator('#redo').click();
 await (await revealControl(page,'#writer-find-open')).click();
 await dialog(page).waitFor({state:'visible'});
 await search(page,'Beta',3);
 await page.locator('#document-find-close').click();
}
export async function verifySlidesFind(page){
 await (await revealControl(page,'#slide-insert-text')).click();
 await (await revealControl(page,'#slide-text-editor')).fill('Alpha keep Alpha');
 await (await revealControl(page,'#slide-add')).click();
 await (await revealControl(page,'#slide-insert-text')).click();
 await (await revealControl(page,'#slide-text-editor')).fill('Alpha');
 await (await revealControl(page,'#slides-find-open')).click();
 await dialog(page).waitFor({state:'visible'});
 await search(page,'Alpha',3);
 await page.locator('.document-find-hit').first().click();
 await page.locator('#document-find-replacement').fill('Beta');
 await page.locator('#document-find-replace-all').click();
 await dialog(page).waitFor({state:'visible'});
 await search(page,'Beta',3);
 await page.locator('#document-find-close').click();
 await page.locator('#undo').click();
 await (await revealControl(page,'#slides-find-open')).click();
 await dialog(page).waitFor({state:'visible'});
 await search(page,'Alpha',3);
 await page.locator('#document-find-close').click();
 await page.locator('#redo').click();
 await (await revealControl(page,'#slides-find-open')).click();
 await dialog(page).waitFor({state:'visible'});
 await search(page,'Beta',3);
 await page.locator('#document-find-close').click();
}
