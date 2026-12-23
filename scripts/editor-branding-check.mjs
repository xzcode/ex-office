// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';

/** Assert the names users actually see, not just the executable basename. */
export async function verifyEditorBranding(page,editor,version){
 const name=editor?.name??'EX Office',brand=editor?.brandKey??'office-ex';
 const label=page.locator('#brand-name'),footer=page.locator('#footer-version'),about=page.locator('#about');
 await label.waitFor({state:'visible'});
 assert.equal(await label.textContent(),name);
 assert.equal(await footer.textContent(),name+' · '+version);
 assert.ok((await page.locator('#home').getAttribute('aria-label'))?.includes(name));
 if(editor)assert.ok(!(await page.locator('#home').getAttribute('aria-label'))?.includes('EX Office'));
 assert.ok((await about.getAttribute('aria-label'))?.includes(name));
 await about.click();const dialog=page.locator('#about-dialog');await dialog.waitFor({state:'visible'});
 assert.ok((await page.locator('#about-title').textContent())?.includes(name));
 assert.equal(await page.locator('#about-product-name').textContent(),name);
 assert.equal(await page.locator('#about-version').textContent(),version);
 await page.waitForFunction(key=>{const image=document.querySelector('#about-product-icon');return image?.complete&&image.naturalWidth===128&&image.getAttribute('src')==='./'+key+'.png';},brand);
 await dialog.locator('button[value=close]').click();await dialog.waitFor({state:'hidden'});
}
