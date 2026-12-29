// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
const sources={
 '20:68':'=ACCRINT(DATE(2008,3,1),DATE(2008,9,1),DATE(2008,5,1),0.1,1000,2,0)',
 '21:68':'=AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)',
 '22:68':'=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)',
 '23:68':'=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,BO20,100,2,1)',
 '24:68':'=ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,BP23,100,2,1)',
 '25:68':'=ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,BO20,100,2,0)',
 '26:68':'=ODDLYIELD(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,BP25,100,2,0)',
 '27:68':'=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(7,)',
 '28:68':'=LAMBDA(x,y,IF(ISOMITTED(y),"omitted","provided"))(1,0)'
};
export async function verifyM52OddCoupon(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&(typeof expected==='number'?Math.abs(Number(c.textContent)-expected)<1e-8:c.textContent===expected);},{at,expected});};
 await type('BO20','0.0625');
 for(const [key,source]of Object.entries(sources))await type('BP'+key.split(':')[0],source);
 for(const [at,expected]of [['BP20',50*60/180],['BP21',360],['BP22',776],['BP23',113.59771747407882],['BP24',.0625],['BP25',(100+1.875*240/180)/(1+.0625/2*128/180)-1.875*112/180],['BP26',.0625],['BP27',7],['BP28','provided']])await value(at,expected);
 await type('BO20','0.05');await value('BP24',.05);await value('BP26',.05);
 await type('BP28','=LAMBDA(x,y,IF(ISOMITTED(y),"omitted","provided"))(1,)');await value('BP28','omitted');
}
export function verifySavedM52OddCoupon(document){
 const sheet=document.sheets.find(s=>s.cells['20:68']?.value.source===sources['20:68']);assert.ok(sheet,'M52g persisted sheet');
 for(const [key,source]of Object.entries(sources)){
  const expected=key==='28:68'?'=LAMBDA(x,y,IF(ISOMITTED(y),"omitted","provided"))(1,)':source;
  assert.equal(sheet.cells[key]?.value.source,expected,key);
 }
}
