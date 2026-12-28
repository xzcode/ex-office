// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
const sources={'20:64':'=BESSELJ(1.9,2)','21:64':'=BESSELI(1.5,1)','22:64':'=BESSELK(1.5,1)','23:64':'=BESSELY(2.5,1)','24:64':'=FORMULATEXT(BL20)','26:64':'=RANDARRAY(2,2,1,10,TRUE)','29:64':'=SUM(BL26#)'};
export async function verifyM52Engineering(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&(typeof expected==='number'?Math.abs(Number(c.textContent)-expected)<1e-8:c.textContent===expected);},{at,expected});};
 for(const [key,source]of Object.entries(sources))await type('BL'+key.split(':')[0],source);
 for(const [at,expected]of [['BL20',.32992572769238715],['BL21',.98166642857790776],['BL22',.2773878004568438],['BL23',.14591813796678579],['BL24','=BESSELJ(1.9,2)']])await value(at,expected);
 await go('BL26:BM29');
 const verifyRandom=()=>page.waitForFunction(()=>{
  const addresses=['BL26','BM26','BL27','BM27','BL29'];
  const cells=addresses.map(at=>document.querySelector('[data-address="'+at+'"]'));
  if(cells.some(c=>!c||c.dataset.calculationState!=='valid'))return false;
  const values=cells.map(c=>Number(c.textContent));
  return values.slice(0,4).every(v=>Number.isInteger(v)&&v>=1&&v<=10)&&values.slice(0,4).reduce((a,b)=>a+b,0)===values[4];
 });
 await verifyRandom();
 await page.locator('#sheets-scroll').press('F9');await verifyRandom();
 await go('BL27');assert.equal(await formula.inputValue(),sources['26:64']);assert.equal(await formula.evaluate(el=>el.readOnly),true);
}
export function verifySavedM52Engineering(document){
 const sheet=document.sheets.find(s=>s.cells['20:64']?.value.source===sources['20:64']);assert.ok(sheet,'M52e persisted sheet');
 for(const [key,source]of Object.entries(sources))assert.equal(sheet.cells[key]?.value.source,source,key);
 for(const key of ['26:65','27:64','27:65'])assert.equal(sheet.cells[key],undefined,'Random spill must not create source cells '+key);
}
