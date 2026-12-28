// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
const sources={'20:66':'=ASC("ＡＢＣカタカナ")','21:66':'=JIS("ABCｶﾀｶﾅ")','22:66':'=DBCS("ABCｶﾀｶﾅ")','23:66':'=BAHTTEXT(1234)','24:66':'=LENB("Excel")','25:66':'=LEFTB("Excel",2)','26:66':'=RIGHTB("Excel",2)','27:66':'=MIDB("Excel",2,3)','28:66':'=FINDB("c","Excel")','29:66':'=SEARCHB("C","Excel")','30:66':'=REPLACEB("Excel",1,2,"A")','31:66':'=CELL("address",BN20)'};
export async function verifyM52TextPivot(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 for(const [key,source]of Object.entries(sources)){await go('BN'+key.split(':')[0]);await formula.fill(source);await formula.press('Enter');}
 for(const [row,expected]of [[20,'ABCｶﾀｶﾅ'],[21,'ＡＢＣカタカナ'],[22,'ＡＢＣカタカナ'],[23,'หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'],[24,'5'],[25,'Ex'],[26,'el'],[27,'xce'],[28,'3'],[29,'3'],[30,'Acel'],[31,'$BN$20']]){
  await go('BN'+row);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&c.textContent===expected;},{at:'BN'+row,expected});
 }
}
export function verifySavedM52TextPivot(document){
 const sheet=document.sheets.find(s=>s.cells['20:66']?.value.source===sources['20:66']);assert.ok(sheet,'M52f persisted text sheet');
 for(const [key,source]of Object.entries(sources))assert.equal(sheet.cells[key]?.value.source,source,key);
}
