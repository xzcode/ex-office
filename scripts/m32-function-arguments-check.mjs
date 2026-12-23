// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';

/** Real dialog, worksheet, worker preview and transaction checks for native gates. */
export async function verifyM32FunctionArguments(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const dialog=page.locator('#sheets-function-dialog'),apply=page.locator('#sheets-function-arguments-apply');
 const arg=index=>page.locator('#sheets-function-arg-'+index);
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const visibleValue=async(at,value)=>page.waitForFunction(({at,value})=>document.querySelector('[data-address="'+at+'"]')?.textContent===value,{at,value});
 const preview=async(id,value,state='valid')=>page.waitForFunction(({id,value,state})=>{const output=document.getElementById(id);return output?.dataset.state===state&&output.textContent===value;},{id,value,state});
 const choose=async name=>{await page.locator('#sheets-function-search').fill(name);await page.locator('#sheets-function-list').selectOption(name);await page.locator('#sheets-function-insert').click();await apply.waitFor({state:'visible'});};
 const open=async at=>{await go(at);await page.locator('#sheets-insert-function').click();await dialog.waitFor({state:'visible'});};
 const confirm=async()=>{await apply.click();await dialog.waitFor({state:'hidden'});};
 const cancel=async()=>{await page.locator('#sheets-function-close').click();await dialog.waitFor({state:'hidden'});};

 await type('W1','2');await type('W2','3');await type('W3','5');
 await open('X1');await choose('ROUND');
 assert.equal(await apply.isDisabled(),true,'A new required argument is not silently replaced by zero');
 assert.equal(await arg(0).getAttribute('required'),'');
 await arg(0).fill('1.475');await arg(1).fill('2');
 await preview('sheets-function-arg-value-0','1.475');await preview('sheets-function-result','1.48');await preview('sheets-function-formula-result','1.48');
 assert.equal(await formula.inputValue(),'','Previews must not rewrite the formula draft');
 await confirm();await visibleValue('X1','1.48');
 await page.locator('#undo').click();await visibleValue('X1','');
 await page.locator('#redo').click();await visibleValue('X1','1.48');

 // Editing an existing function starts with its original arguments. Cancel has
 // no transaction: the next undo must remove the earlier, single confirmation.
 await open('X1');assert.equal(await arg(0).inputValue(),'1.475');assert.equal(await arg(1).inputValue(),'2');
 await arg(0).fill('9.999');await preview('sheets-function-result','10');await cancel();
 assert.equal(await formula.inputValue(),'=ROUND(1.475,2)');await visibleValue('X1','1.48');
 await page.locator('#undo').click();await visibleValue('X1','');
 await page.locator('#redo').click();await visibleValue('X1','1.48');

 // The caret selects the inner SUM. Its parent expression and suffix survive.
 await type('X2','=1+ROUND(SUM(W1:W2),1)*2');await visibleValue('X2','11');
 await formula.focus();await formula.evaluate(input=>{const at=input.value.indexOf('W1')+1;input.setSelectionRange(at,at);});
 await page.locator('#sheets-insert-function').click();await dialog.waitFor({state:'visible'});
 assert.equal(await page.locator('.sheets-function-current-name').textContent(),'SUM');assert.equal(await arg(0).inputValue(),'W1:W2');
 await arg(0).fill('W1:W3');await preview('sheets-function-result','10');await preview('sheets-function-formula-result','21');
 await confirm();await visibleValue('X2','21');assert.equal(await formula.inputValue(),'=1+ROUND(SUM(W1:W3),1)*2');
 await page.locator('#undo').click();await visibleValue('X2','11');await page.locator('#redo').click();await visibleValue('X2','21');

 // Range picking uses a real mouse drag while the full dialog is collapsed.
 // Its saved target stays X3 even though the grid selection temporarily moves.
 await open('X3');await choose('SUM');await arg(0).fill('W3');
 await arg(0).press('F4');assert.equal(await arg(0).inputValue(),'$W$3');
 await arg(0).press('F4');await arg(0).press('F4');await arg(0).press('F4');assert.equal(await arg(0).inputValue(),'W3');
 await page.locator('#sheets-function-arg-range-0').click();await dialog.waitFor({state:'hidden'});
 const picker=page.locator('#sheets-function-range-picker');await picker.waitFor({state:'visible'});
 const first=await page.locator('[data-address="W1"]').boundingBox(),last=await page.locator('[data-address="W2"]').boundingBox();
 assert.ok(first&&last,'Range source cells are mounted in the real grid');
 await page.mouse.move(first.x+first.width/2,first.y+first.height/2);await page.mouse.down();
 await page.mouse.move(last.x+last.width/2,last.y+last.height/2,{steps:5});await page.mouse.up();
 const selected=await page.locator('#sheets-function-range-reference').inputValue();assert.match(selected,/!\$W\$1:\$W\$2$/);
 await page.locator('#sheets-function-range-done').click();await dialog.waitFor({state:'visible'});await picker.waitFor({state:'hidden'});
 assert.equal(await arg(0).inputValue(),selected);await preview('sheets-function-result','5');assert.equal(await address.inputValue(),'X3');
 await page.locator('#sheets-function-arg-range-0').click();await picker.waitFor({state:'visible'});
 await page.locator('#sheets-function-range-reference').fill('W3');await page.locator('#sheets-function-range-cancel').click();await dialog.waitFor({state:'visible'});
 assert.equal(await arg(0).inputValue(),selected,'Cancel range picking restores the previous argument');
 await confirm();await visibleValue('X3','5');assert.equal(await address.inputValue(),'X3');
 await visibleValue('W1','2');await visibleValue('W2','3');
 await page.locator('#undo').click();await visibleValue('X3','');await page.locator('#redo').click();await visibleValue('X3','5');

 // A nested wizard confirms into the parent draft; only its outer confirmation
 // produces a worksheet transaction.
 await open('X4');await choose('ROUND');await page.locator('#sheets-function-arg-nested-0').click();await choose('SUM');
 await arg(0).fill('W1:W2');await preview('sheets-function-result','5');await apply.click();
 assert.equal(await page.locator('.sheets-function-current-name').textContent(),'ROUND');assert.equal(await arg(0).inputValue(),'SUM(W1:W2)');
 assert.equal(await formula.inputValue(),'');assert.equal(await apply.isDisabled(),true);
 await arg(1).fill('0');await preview('sheets-function-formula-result','5');await confirm();await visibleValue('X4','5');
 assert.equal(await formula.inputValue(),'=ROUND(SUM(W1:W2),0)');
 await page.locator('#undo').click();await visibleValue('X4','');await page.locator('#redo').click();await visibleValue('X4','5');

 await open('X5');await choose('SQRT');await arg(0).fill('-1');await preview('sheets-function-result','#NUM!','error');
 assert.equal(await apply.isEnabled(),true,'A calculated error is a valid formula, not a syntax failure');await cancel();
 await open('X5');await choose('IF');await arg(0).fill('TRUE');await arg(1).fill('NO_SUCH_FUNCTION(1)');await arg(2).fill('0');
 await page.waitForFunction(()=>document.getElementById('sheets-function-result')?.dataset.state==='unsupported');
 assert.notEqual(await page.locator('#sheets-function-result').textContent(),'0');await cancel();assert.equal(await formula.inputValue(),'');

 // Shift+F3 is a real keyboard entry. Enter cannot apply during composition,
 // and the completed Unicode literal still goes through the ordinary commit.
 await go('X6');await formula.focus();await formula.press('Shift+F3');await dialog.waitFor({state:'visible'});await choose('LEN');
 await arg(0).dispatchEvent('compositionstart');await arg(0).fill('"文本"');await arg(0).press('Enter');
 assert.equal(await dialog.isVisible(),true);assert.equal(await formula.inputValue(),'');
 await arg(0).dispatchEvent('compositionend');await preview('sheets-function-result','2');await arg(0).press('Enter');await dialog.waitFor({state:'hidden'});await visibleValue('X6','2');
 await page.locator('#undo').click();await visibleValue('X6','');await page.locator('#redo').click();await visibleValue('X6','2');
 return {scope:'function arguments, independent previews, caret and nested editing, true grid range selection, cancellation, IME and single undo/redo',cells:['X1','X2','X3','X4','X6']};
}

export function verifySavedM32FunctionArguments(document){
 const sheet=document.sheets.find(sheet=>sheet.cells['2:24']?.value.source==='=1+ROUND(SUM(W1:W3),1)*2');
 assert.ok(sheet,'Saved worksheet retains the function wizard changes');
 assert.equal(sheet.cells['1:24']?.value.source,'=ROUND(1.475,2)');
 assert.match(sheet.cells['3:24']?.value.source,/^=SUM\('[^']*(?:''[^']*)*'!\$W\$1:\$W\$2\)$/);
 assert.equal(sheet.cells['4:24']?.value.source,'=ROUND(SUM(W1:W2),0)');
 assert.equal(sheet.cells['6:24']?.value.source,'=LEN("文本")');
 for(const [row,value] of [[1,2],[2,3],[3,5]])assert.equal(sheet.cells[row+':23']?.value.value,value);
}
