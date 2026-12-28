// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
const sources={'20:58':'=MMULT({1,2;3,4},{5;6})','23:58':'=MUNIT(2)','27:58':'=MINVERSE({1,2;3,4})','30:58':'=FREQUENCY({1,2,3,4,9},{2;4})','34:58':'=TREND({3;5;7},{1;2;3},{4;5})','37:58':'=LINEST({3;5;7},{1;2;3})','40:58':'=GROWTH({2;4;8},,{4;5})','43:58':'=LOGEST({2;4;8})','46:58':'=MDETERM({1,2;3,4})'};
export async function verifyM52Matrix(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&Math.abs(Number(c.textContent)-expected)<1e-9;},{at,expected});};
 for(const [key,source]of Object.entries(sources)){const [r]=key.split(':');await type('BF'+r,source);}
 for(const [at,expected]of [['BF20',17],['BF21',39],['BF23',1],['BG24',1],['BF27',-2],['BG28',-.5],['BF30',2],['BF31',2],['BF32',1],['BF34',9],['BF35',11],['BF37',2],['BG37',1],['BF40',16],['BF41',32],['BF43',2],['BG43',1],['BF46',-2]])await value(at,expected);
 await go('BF21');assert.equal(await formula.inputValue(),sources['20:58']);assert.equal(await formula.evaluate(el=>el.readOnly),true,'Spill result is read-only');
}
export function verifySavedM52Matrix(document){
 const sheet=document.sheets.find(s=>s.cells['20:58']?.value.source===sources['20:58']);assert.ok(sheet,'M52b persisted sheet');
 for(const [key,source]of Object.entries(sources))assert.equal(sheet.cells[key]?.value.source,source,key);
 for(const key of ['21:58','24:59','35:58','37:59','41:58'])assert.equal(sheet.cells[key],undefined,'Spill is not an independent source cell: '+key);
}
