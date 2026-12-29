// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
const sources={'20:60':'=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,BG20,100,2,0)','21:60':'=YIELD(DATE(2008,2,15),DATE(2017,11,15),0.0575,BH20,100,2,0)','22:60':'=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)','23:60':'=VDB(2400,300,10,0,1)','24:60':'=ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)'};
export async function verifyM52Finance(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&Math.abs(Number(c.textContent)-expected)<1e-8;},{at,expected});};
 await type('BG20','0.05');
 for(const [key,source]of Object.entries(sources)){await type('BH'+key.split(':')[0],source);}
 await value('BH21',.05);await value('BH22',181);await value('BH23',480);await value('BH24',100*75/365);
 await type('BG20','0.065');await value('BH20',94.63436162132213);await value('BH21',.065);
 await go('BH21');assert.equal(await formula.inputValue(),sources['21:60']);
}
export function verifySavedM52Finance(document){
 const sheet=document.sheets.find(s=>s.cells['20:60']?.value.source===sources['20:60']);assert.ok(sheet,'M52c persisted worksheet');
 for(const [key,source]of Object.entries(sources))assert.equal(sheet.cells[key]?.value.source,source,key);
}
