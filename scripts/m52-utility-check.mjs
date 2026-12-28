// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
const sources={'24:62':'=SUBTOTAL(109,BI20:BI22)','25:62':'=SUBTOTAL(9,BI20:BI22)','26:62':'=AGGREGATE(14,6,BI20:BI22,2)','27:62':'=LOOKUP(2.5,BI20:BI22)','29:62':'=TEXTSPLIT("a,b;c,d",",",";")','32:62':'=DOLLAR(1234.567,2)'};
export async function verifyM52Utility(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&c.textContent===expected;},{at,expected});};
 for(const [at,source]of [['BI20','1'],['BI21','2'],['BI22','3']])await type(at,source);
 for(const [key,source]of Object.entries(sources))await type('BJ'+key.split(':')[0],source);
 for(const [at,expected]of [['BJ24','6'],['BJ25','6'],['BJ26','2'],['BJ27','2'],['BJ29','a'],['BK29','b'],['BJ30','c'],['BK30','d'],['BJ32','$1,234.57']])await value(at,expected);
 await go('BI21');await (await revealControl(page,'#sheet-hide-rows')).click();
 await value('BJ24','4');await value('BJ25','6');
 await go('BI20:BI22');await (await revealControl(page,'#sheet-unhide-rows')).click();
 await value('BJ24','6');
 await type('BI22','4');await value('BJ24','7');await value('BJ26','2');
}
export function verifySavedM52Utility(document){
 const sheet=document.sheets.find(s=>s.cells['24:62']?.value.source===sources['24:62']);assert.ok(sheet,'M52d persisted sheet');
 for(const [key,source]of Object.entries(sources))assert.equal(sheet.cells[key]?.value.source,source,key);
 for(const key of ['29:63','30:62','30:63'])assert.equal(sheet.cells[key],undefined,'Derived text spill '+key);
}
