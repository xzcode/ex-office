// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
export async function verifyM52Statistics(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula'),scroll=page.locator('#sheets-scroll');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&Math.abs(Number(c.textContent)-expected)<1e-9;},{at,expected});};
 for(const [at,v]of [['BC20','1'],['BC21','2'],['BC22','3'],['BC23','4'],['BD20','0.1'],['BD21','0.2'],['BD22','0.3'],['BD23','0.4']])await type(at,v);
 await go('BD24');await formula.fill('=PERCENTRANK.');
 await page.locator('#sheets-function-suggestions').waitFor({state:'visible'});
 const originalTop=await scroll.evaluate(el=>{const top=el.scrollTop;el.scrollTop+=24;el.dispatchEvent(new Event('scroll'));return top;});
 assert.equal(await formula.evaluate(el=>document.activeElement===el),true);
 await page.locator('#sheets-function-suggestions').waitFor({state:'visible',timeout:2000});
 await scroll.evaluate((el,top)=>{el.scrollTop=top;el.dispatchEvent(new Event('scroll'));},originalTop);
 await page.locator('#sheets-function-suggestions').waitFor({state:'visible',timeout:2000});
 await page.locator('[data-function="PERCENTRANK.INC"]').click();assert.equal(await formula.inputValue(),'=PERCENTRANK.INC(');
 await formula.press('Escape');await formula.press('Escape');
 for(const [at,source,expected]of [['BD24','=SUM(1,2)',3],['BD25','=PROB(BC20:BC23,BD20:BD23,2)',.2]]){await type(at,source);await value(at,expected);}
 for(const [at,source,expected]of [['BD26','=1+1',2],['BD27','=F.TEST(BC20:BC23,BC20:BC23)',1]]){await type(at,source);await value(at,expected);}
 for(const [at,source,expected]of [['BD28','=Z.TEST(BC20:BC23,2.5,1)',.5],['BD29','=PERCENTRANK.INC(BC20:BC23,2)',.333]]){await type(at,source);await value(at,expected);}
 await type('BD21','0.1');await type('BD23','0.5');await value('BD25',.1);
 await go('BD25');assert.equal(await formula.inputValue(),'=PROB(BC20:BC23,BD20:BD23,2)');
}
export function verifySavedM52Statistics(document){
 const sheet=document.sheets.find(s=>s.cells['25:56']?.value.source==='=PROB(BC20:BC23,BD20:BD23,2)');assert.ok(sheet,'M52 persisted worksheet');
 assert.equal(sheet.cells['27:56']?.value.source,'=F.TEST(BC20:BC23,BC20:BC23)');
 assert.equal(sheet.cells['28:56']?.value.source,'=Z.TEST(BC20:BC23,2.5,1)');
 assert.equal(sheet.cells['29:56']?.value.source,'=PERCENTRANK.INC(BC20:BC23,2)');
}
