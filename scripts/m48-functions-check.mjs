// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
export async function verifyM48Functions(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);try{await page.waitForFunction(({at,expected})=>document.querySelector('[data-address="'+at+'"]')?.textContent===expected,{at,expected},{timeout:10000});}catch(e){const actual=await page.locator('[data-address="'+at+'"]').textContent().catch(()=>'(not visible)');throw Error(at+': expected '+expected+', got '+actual+', formula '+await formula.inputValue(),{cause:e});}};
 await go('AH10');await page.locator('#sheets-insert-function').click();
 const dialog=page.locator('#sheets-function-dialog');await dialog.waitFor({state:'visible'});
 await page.locator('#sheets-function-category').selectOption('engineering');
 await page.locator('#sheets-function-search').fill('CONVERT');
 await page.locator('#sheets-function-list').selectOption('CONVERT');
 await page.locator('#sheets-function-insert').click();
 await page.locator('#sheets-function-arg-0').fill('1');
 await page.locator('#sheets-function-arg-1').fill('"km"');
 await page.locator('#sheets-function-arg-2').fill('"m"');
 await page.waitForFunction(()=>document.getElementById('sheets-function-result')?.dataset.state==='valid'&&document.getElementById('sheets-function-result')?.textContent==='1000');
 await page.locator('#sheets-function-arguments-apply').click();await dialog.waitFor({state:'hidden'});
 await value('AH10','1000');
 for(const [at,source,expected]of [
  ['AI10','=ROW()','10'],['AJ10','=COLUMN(AH10)','34'],['AK10','=ISFORMULA(AH10)','TRUE'],
  ['AH11','=BINOM.DIST(2,4,0.5,FALSE)','0.375'],['AI11','=TEXTAFTER("a-b-c","-",-1)','c'],['AJ11','=IMPRODUCT("1+i","1-i")','2']
 ]){await type(at,source);await value(at,expected);}
 await type('AH10','1000');await value('AK10','FALSE');
 await type('AH10','=CONVERT(2,"km","m")');await value('AH10','2000');await value('AK10','TRUE');
}
export function verifySavedM48Functions(document){
 const sheet=document.sheets.find(s=>s.cells['10:34']?.value.source==='=CONVERT(2,"km","m")');assert.ok(sheet,'M48 persisted source sheet');
 for(const [key,source]of Object.entries({'10:34':'=CONVERT(2,"km","m")','10:35':'=ROW()','10:36':'=COLUMN(AH10)','10:37':'=ISFORMULA(AH10)','11:34':'=BINOM.DIST(2,4,0.5,FALSE)','11:35':'=TEXTAFTER("a-b-c","-",-1)','11:36':'=IMPRODUCT("1+i","1-i")'})){
  assert.equal(sheet.cells[key]?.value.source,source,key);
 }
}
