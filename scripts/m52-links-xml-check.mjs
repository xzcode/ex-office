// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
const sources={
 '20:70':'=ECMA.CEILING(-7,2)',
 '21:70':'=INFO("recalc")',
 '22:70':'=FILTERXML("<r><v>one</v><v>two</v></r>","//v")',
 '25:70':'=HYPERLINK("#BR30","Jump")',
 '26:70':'=HYPERLINK("https://example.com/path","Website")',
 '27:70':'=HYPERLINK("file:///tmp/example","Blocked")',
 '28:70':'=HYPERLINK(BQ20,"Dynamic")'
};
export async function verifyM52LinksXml(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&c.textContent===expected;},{at,expected});};
 await type('BQ20','#BR30');
 for(const [key,source]of Object.entries(sources))await type('BR'+key.split(':')[0],source);
 for(const [at,expected]of [['BR20','-6'],['BR21','Automatic'],['BR22','one'],['BR23','two'],['BR25','Jump'],['BR26','Website'],['BR27','Blocked'],['BR28','Dynamic']])await value(at,expected);
 assert.equal(await page.locator('[data-address="BR27"]').getAttribute('data-hyperlink'),null);
 await go('BR25');
 assert.equal(await page.locator('[data-address="BR25"]').getAttribute('data-hyperlink'),'cell');
 // macOS maps Control-click to a secondary click; use the platform's primary shortcut.
 const modifier=process.platform==='darwin'?'Meta':'Control';
 // Keyboard and pointer activation must leave ordinary selection/editing intact.
 await page.locator('#sheets-scroll').press(`${modifier}+Enter`);
 await page.waitForFunction(()=>document.querySelector('#sheets-address')?.value==='BR30');
 await type('BQ20','#BR31');await value('BR28','Dynamic');
 await page.locator('[data-address="BR28"]').click({modifiers:[modifier]});
 await page.waitForFunction(()=>document.querySelector('#sheets-address')?.value==='BR31');
}
export function verifySavedM52LinksXml(document){
 const sheet=document.sheets.find(s=>s.cells['20:70']?.value.source===sources['20:70']);assert.ok(sheet,'M52h persisted sheet');
 for(const [key,source]of Object.entries(sources))assert.equal(sheet.cells[key]?.value.source,source,key);
 assert.equal(sheet.cells['23:70'],undefined,'FILTERXML child must not become a source cell');
}
