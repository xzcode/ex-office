// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
const sources={'20:54':'=BETA.DIST(BA20,2,2,TRUE)','21:54':'=GAMMA.DIST(2,1,2,TRUE)','22:54':'=CHISQ.DIST.RT(2,2)','23:54':'=F.DIST(1,2,2,TRUE)','24:54':'=T.DIST(1,1,TRUE)','25:54':'=DISC(DATE(2024,1,1),DATE(2024,7,1),95,100,0)'};
export async function verifyM50StatFin(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&Math.abs(Number(c.textContent)-expected)<1e-9;},{at,expected});};
 await type('BA20','0.5');
 for(const [at,source,expected]of [['BB20',sources['20:54'],.5],['BB21',sources['21:54'],1-Math.exp(-1)],['BB22',sources['22:54'],Math.exp(-1)],['BB23',sources['23:54'],.5],['BB24',sources['24:54'],.75],['BB25',sources['25:54'],.1]]){
  await type(at,source);await value(at,expected);
 }
 await type('BA20','0.25');await value('BB20',.15625);
 await type('BA20','0.5');await value('BB20',.5);
 await go('BB20');assert.equal(await formula.inputValue(),sources['20:54']);
}
export function verifySavedM50StatFin(document){
 const sheet=document.sheets.find(s=>s.cells['20:54']?.value.source===sources['20:54']);assert.ok(sheet,'M50 persisted worksheet');
 for(const [key,source]of Object.entries(sources))assert.equal(sheet.cells[key]?.value.source,source,key);
}
