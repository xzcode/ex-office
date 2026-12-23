// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';

/** Native worker/grid coverage; derived values must never become source cells. */
export async function verifyM34DynamicArrays(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula'),scroll=page.locator('#sheets-scroll');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const values=async expected=>page.waitForFunction(expected=>Object.entries(expected).every(([at,value])=>document.querySelector('[data-address="'+at+'"]')?.textContent===value),expected);

 await type('AA1','=SEQUENCE(2,2)');await go('AB2');await values({AA1:'1',AB1:'2',AA2:'3',AB2:'4'});
 assert.equal(await formula.inputValue(),'=SEQUENCE(2,2)','A derived cell shows its anchor formula');
 assert.equal(await formula.evaluate(input=>input.readOnly),true);
 assert.equal(await page.locator('[data-address="AB2"]').getAttribute('aria-readonly'),'true');
 assert.equal(await page.locator('[data-address="AB2"]').getAttribute('data-spill-anchor'),'AA1');
 assert.equal(await page.locator('#sheets-insert-function').isDisabled(),true);
 await formula.focus();await page.keyboard.insertText('99');assert.equal(await formula.inputValue(),'=SEQUENCE(2,2)','Typing cannot replace a derived formula');

 await go('AA1:AB2');await (await revealControl(page,'#sheet-statistics-open')).click();
 const stats=page.locator('#sheet-statistics-dialog');await stats.waitFor({state:'visible'});
 assert.equal(await stats.locator('[data-statistic="numericCount"]').textContent(),'4');
 assert.equal(await stats.locator('[data-statistic="sum"]').textContent(),'10');
 await page.locator('#sheet-statistics-close').click();await stats.waitFor({state:'detached'});
 await type('AC1','=SUM(AA1#)');await values({AC1:'10'});

 // Changing the anchor invalidates both the old derived cells and dependants.
 await type('AA1','=SEQUENCE(1,1,9)');await values({AA1:'9',AB1:'',AA2:'',AB2:'',AC1:'9'});
 assert.equal(await page.locator('[data-address="AB2"]').getAttribute('data-spill-anchor'),null);
 await page.locator('#undo').click();await values({AA1:'1',AB1:'2',AA2:'3',AB2:'4',AC1:'10'});
 await page.locator('#redo').click();await values({AA1:'9',AB1:'',AA2:'',AB2:'',AC1:'9'});
 await page.locator('#undo').click();await values({AA1:'1',AB1:'2',AA2:'3',AB2:'4',AC1:'10'});

 await type('AB5','99');await type('AA4','=SEQUENCE(2,2,10)');
 await values({AA4:'#SPILL!',AB4:'',AA5:'',AB5:'99'});
 await go('AB5');assert.equal(await formula.evaluate(input=>input.readOnly),false,'A real obstruction remains editable');
 await scroll.focus();await scroll.press('Delete');await values({AA4:'10',AB4:'11',AA5:'12',AB5:'13'});

 await type('AC3','=LET(total,SUM(AA1#),total*2)');await values({AC3:'20'});
 await type('AC4','=LAMBDA(amount,amount+1)(5)');await values({AC4:'6'});
 await type('AC5','=XLOOKUP(3,AA1:AA2,AB1:AB2,"",0,2)');await values({AC5:'4'});
 return {scope:'native array spill and ghost formula, read-only children, statistics, shrink undo/redo, blocker recovery, spill references, LET/LAMBDA and sorted binary lookup',anchors:['AA1','AA4'],formulas:['AC1','AC3','AC4','AC5']};
}

export function verifySavedM34DynamicArrays(document){
 const sheet=document.sheets.find(sheet=>sheet.cells['1:27']?.value.source==='=SEQUENCE(2,2)');
 assert.ok(sheet,'Saved workbook retains its dynamic array anchor');
 for(const [key,source] of Object.entries({
  '1:27':'=SEQUENCE(2,2)','4:27':'=SEQUENCE(2,2,10)','1:29':'=SUM(AA1#)',
  '3:29':'=LET(total,SUM(AA1#),total*2)','4:29':'=LAMBDA(amount,amount+1)(5)',
  '5:29':'=XLOOKUP(3,AA1:AA2,AB1:AB2,"",0,2)'
 })){
  assert.equal(sheet.cells[key]?.value.kind,'formula',key);assert.equal(sheet.cells[key].value.source,source,key);
 }
 for(const key of ['1:28','2:27','2:28','4:28','5:27','5:28']){
  const cell=sheet.cells[key];assert.ok(!cell||cell.value.kind==='blank','Derived spill value must not become a stored source cell: '+key);
 }
}
