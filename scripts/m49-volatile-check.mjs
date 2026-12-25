// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
const sources={'20:52':'=INDIRECT("AY20")','21:52':'=INDIRECT("R20C51",FALSE)','22:52':'=SUM(OFFSET(AY20,0,0,2,1))','23:52':'=RAND()','24:52':'=RANDBETWEEN(1,1000000000)','25:52':'=TODAY()-INT(NOW())'};
export async function verifyM49Volatile(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula'),scroll=page.locator('#sheets-scroll');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>document.querySelector('[data-address="'+at+'"]')?.textContent===expected,{at,expected});};
 const current=async at=>{await go(at);await page.waitForFunction(at=>document.querySelector('[data-address="'+at+'"]')?.dataset.calculationState==='valid',at);return page.locator('[data-address="'+at+'"]').textContent();};
 await type('AY20','10');await type('AY21','20');
 for(const [at,source,expected]of [['AZ20',sources['20:52'],'10'],['AZ21',sources['21:52'],'10'],['AZ22',sources['22:52'],'30'],['AZ25',sources['25:52'],'0']]){
  await type(at,source);await value(at,expected);
 }
 await type('AY20','40');await value('AZ20','40');await value('AZ21','40');await value('AZ22','60');
 await type('AZ23',sources['23:52']);await type('AZ24',sources['24:52']);
 const before=await current('AZ23');assert.ok(Number(before)>=0&&Number(before)<1);
 await scroll.focus();await scroll.press('F9');
 await page.waitForFunction(({before})=>{const c=document.querySelector('[data-address="AZ23"]');return c?.dataset.calculationState==='valid'&&c.textContent!==before;},{before});
 assert.ok(Number(await current('AZ23'))>=0&&Number(await current('AZ23'))<1);
 await go('AZ23');assert.equal(await formula.inputValue(),sources['23:52'],'F9 preserves formula source');
 const integer=Number((await current('AZ24')).replaceAll(',',''));assert.ok(Number.isInteger(integer)&&integer>=1&&integer<=1000000000);
}
export function verifySavedM49Volatile(document){
 const sheet=document.sheets.find(s=>s.cells['20:52']?.value.source===sources['20:52']);assert.ok(sheet,'M49 persisted worksheet');
 for(const [key,source]of Object.entries(sources))assert.equal(sheet.cells[key]?.value.source,source,key);
}
