// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';

/** A real workspace check, reusable by extracted/native installed-app gates. */
export async function verifyM31Formulas(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula'),scroll=page.locator('#sheets-scroll'),editor=page.locator('#sheets-cell-editor');
 const go=async text=>{await address.fill(text);await address.press('Enter');};
 const type=async(at,text)=>{await go(at);await formula.fill(text);await formula.press('Enter');};
 await type('T1','4');await type('T2','6');await go('U1');
 const before=await page.locator('#document-status').textContent();
 await formula.fill('=SU');
 await page.locator('#sheets-function-suggestions').waitFor({state:'visible'});
 const originalTop=await scroll.evaluate(el=>{const top=el.scrollTop;el.scrollTop+=24;el.dispatchEvent(new Event('scroll'));return top;});
 assert.equal(await formula.evaluate(el=>document.activeElement===el),true,'Grid scroll must preserve formula focus');
 await page.locator('#sheets-function-suggestions').waitFor({state:'visible',timeout:2000});
 // The grid is virtualized: a 24px scroll can move the original cell out
 // of the rendered viewport. Restore it before testing the committed value.
 await scroll.evaluate((el,top)=>{el.scrollTop=top;el.dispatchEvent(new Event('scroll'));},originalTop);
 await page.waitForFunction(()=>!!document.querySelector('[data-address="U1"]'));
 await page.locator('#sheets-function-suggestions').waitFor({state:'visible',timeout:2000});
 await page.locator('[data-function="SUM"]').click();
 assert.equal(await formula.inputValue(),'=SUM(');
 await formula.press('Escape'); // First Escape dismisses the argument helper.
 assert.equal(await formula.inputValue(),'=SUM(');
 await formula.press('Escape');assert.equal(await formula.inputValue(),'');
 assert.equal(await page.locator('#document-status').textContent(),before,'Cancelling completion must not commit a document transaction');
 await formula.fill('=SU');await formula.press('Tab');assert.equal(await formula.inputValue(),'=SUBSTITUTE(','Alphabetical suggestions remain keyboard selectable');
 await formula.press('Escape');await formula.press('Escape');
 await formula.fill('=SUM');await formula.press('Tab');assert.equal(await formula.inputValue(),'=SUM(');
 await page.keyboard.insertText('T1:T2)');await formula.press('Enter');
 await go('U1');assert.equal(await formula.inputValue(),'=SUM(T1:T2)');
 await page.waitForFunction(()=>document.querySelector('[data-address="U1"]')?.textContent==='10');
 await page.locator('#undo').click();await page.waitForFunction(()=>document.querySelector('[data-address="U1"]')?.textContent==='');
 await page.locator('#redo').click();await page.waitForFunction(()=>document.querySelector('[data-address="U1"]')?.textContent==='10');
 await go('U2');await formula.fill('=IF(T1>0,SU,0)');
 await formula.evaluate(input=>{const p=input.value.indexOf('SU')+2;input.setSelectionRange(p,p);input.dispatchEvent(new Event('select'));});
 await page.locator('[data-function="SUM"]').click();assert.equal(await formula.inputValue(),'=IF(T1>0,SUM(,0)');
 await page.keyboard.insertText('T1:T2)');await formula.press('Enter');await page.waitForFunction(()=>document.querySelector('[data-address="U2"]')?.textContent==='10');
 await go('U3');await formula.fill('=T1');await formula.press('F4');assert.equal(await formula.inputValue(),'=$T$1');await formula.press('F4');assert.equal(await formula.inputValue(),'=T$1');await formula.press('F4');assert.equal(await formula.inputValue(),'=$T1');await formula.press('F4');assert.equal(await formula.inputValue(),'=T1');await formula.press('Escape');
 await scroll.focus();await scroll.press('F2');await editor.fill('=SUM(');
 await formula.focus();await formula.fill('=SUM(T1:T2)');assert.equal(await editor.inputValue(),'=SUM(T1:T2)','Formula bar and cell draft must remain synchronized');await formula.press('Enter');await page.waitForFunction(()=>document.querySelector('[data-address="U3"]')?.textContent==='10');
 await go('U4');await page.locator('#sheets-insert-function').click();const dialog=page.locator('#sheets-function-dialog');await dialog.waitFor({state:'visible'});
 await page.locator('#sheets-function-search').fill('ROUND');await page.locator('#sheets-function-list').selectOption('ROUND');
 assert.ok((await page.locator('#sheets-function-details').textContent()).includes('num_digits'));
 await page.locator('#sheets-function-insert').click();
 await page.locator('#sheets-function-arg-0').fill('1.475');await page.locator('#sheets-function-arg-1').fill('2');await page.locator('#sheets-function-arguments-apply').click();await page.waitForFunction(()=>document.querySelector('[data-address="U4"]')?.textContent==='1.48');
 // Unsupported functions remain visible as uncalculated source, never a fabricated zero.
 await go('U5');await formula.fill('=NO_SUCH_FUNCTION(');await page.locator('.formula-unsupported').waitFor({state:'visible'});await formula.press('Escape');await formula.press('Escape');
 await go('U6');await formula.fill('=SUM(');await formula.dispatchEvent('compositionstart');
 await page.locator('#sheets-formula-assistance').waitFor({state:'hidden'});
 await formula.dispatchEvent('compositionend');await formula.press('Escape');await formula.press('Escape');
 await type('U7','=IFNA(XLOOKUP(6,T1:T2,T1:T2),0)');await page.waitForFunction(()=>document.querySelector('[data-address="U7"]')?.textContent==='6');
 await type('U8','=DAYS(DATE(2024,3,1),DATE(2024,2,28))');await page.waitForFunction(()=>document.querySelector('[data-address="U8"]')?.textContent==='2');
 return{scope:'formula completion, nested arguments, F4, function library, synchronized drafts, cancellation and native undo/redo',cells:['U1','U2','U3','U4','U7','U8']};
}

export function verifySavedM31Formulas(document){
 const sheet=document.sheets.find(s=>s.cells['7:21']?.value.source==='=IFNA(XLOOKUP(6,T1:T2,T1:T2),0)');
 assert.ok(sheet,'Saved worksheet retains the new lookup formula');
 for(const row of [1,2,3,4,7,8])assert.equal(sheet.cells[row+':21']?.value.kind,'formula');
 assert.equal(sheet.cells['8:21'].value.source,'=DAYS(DATE(2024,3,1),DATE(2024,2,28))');
}
