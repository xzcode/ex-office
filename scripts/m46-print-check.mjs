// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import {revealControl} from './ribbon-test-controls.mjs';
/** Real editor controls on a separate simple worksheet, and the main-owned
 * sandboxed native PDF export. No renderer calls an invented print path. */
export async function verifyM46Print(page,app,pdfPath){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,value)=>{await go(at);await formula.fill(value);await formula.press('Enter');};
 for(const [at,v]of [['A1','Title'],['B1','Amount'],['A2','Record 2'],['B2','2'],['A3','Record 3'],['B3','3'],['A4','Record 4'],['B4','4'],['A5','Record 5'],['B5','=SUM(B2:B4)']])await type(at,v);
 await go('A1:B5');await (await revealControl(page,'#sheet-print-open')).click();
 const dialog=page.locator('#sheet-print-dialog');await dialog.waitFor({state:'visible'});
 await page.locator('#sheet-print-selection').click();await page.locator('#sheet-print-paper').selectOption('a4');
 await page.locator('#sheet-print-orientation').selectOption('landscape');await page.locator('#sheet-print-rows').fill('1:1');await page.locator('#sheet-print-row-breaks').fill('4');
 await page.locator('#sheet-print-header').fill('Sales Report');await page.locator('#sheet-print-footer').fill('Page &P / &N');await page.locator('#sheet-print-grid').check();
 await page.locator('#sheet-print-preview-button').click();await dialog.locator('[data-sheet-print-page="1"]').waitFor();
 assert.equal(await dialog.locator('[data-print-story="footer"]').textContent(),'Page 1 / 2');assert.equal(await dialog.locator('[data-print-cell="A1"]').textContent(),'Title');
 await page.locator('#sheet-print-next').click();await dialog.locator('[data-sheet-print-page="2"]').waitFor();
 assert.equal(await dialog.locator('[data-print-story="footer"]').textContent(),'Page 2 / 2');assert.equal(await dialog.locator('[data-print-cell="A1"]').textContent(),'Title');assert.equal(await dialog.locator('[data-print-cell="B5"]').textContent(),'9');
 await page.locator('#sheet-print-apply').click();await dialog.waitFor({state:'detached'});
 await app.evaluate(({dialog},path)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath:path});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},pdfPath);
 await page.locator('#export-pdf').click();
 let bytes;
 for(let i=0;i<240;i++){try{bytes=await readFile(pdfPath);if(bytes.length>100)break;}catch{}const error=page.locator('#message.error');if(await error.count()&&await error.isVisible())throw Error('Native PDF export: '+await error.innerText()+' '+await error.getAttribute('title'));await new Promise(r=>setTimeout(r,250));}
 assert.ok(bytes?.length>100,'Native PDF export did not produce a file');
 assert.equal(bytes.subarray(0,5).toString(),'%PDF-');
 return {pages:2,pdfPath};
}
