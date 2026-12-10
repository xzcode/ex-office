// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';

export async function verifyCommandSearch(page,target,query){
 await page.locator('#ribbon-command-search').click();
 await page.locator('#ribbon-command-dialog').waitFor({state:'visible'});
 await page.locator('#ribbon-command-query').fill(query);
 const result=page.locator('.office-command-result[data-command-target="'+target+'"]');
 await result.waitFor({state:'visible'});
 await result.click();
 await page.locator('#ribbon-command-dialog').waitFor({state:'hidden'});
}
export async function verifyM11Statistics(page){
 const box=page.locator('#sheets-address');
 await box.fill('B1:B4');await box.press('Enter');
 // The M9 fixture ends with a native filter excluding West. Numeric
 // statistics must include the two visible East amounts, 20 and 10.
 await verifyCommandSearch(page,'sheet-statistics-open','statistics');
 const dialog=page.locator('#sheet-statistics-dialog');await dialog.waitFor({state:'visible'});
 assert.equal(await dialog.locator('[data-statistic=numericCount]').textContent(),'2');
 assert.equal(await dialog.locator('[data-statistic=sum]').textContent(),'30');
 assert.equal(await dialog.locator('[data-statistic=mean]').textContent(),'15');
 await page.locator('#sheet-statistics-close').click();
}
export async function verifyM12Slides(page){
 // The preceding cross-slide search fixture has two slides. Exercise an
 // insertion in the middle deliberately, not an append-only layout test.
 const thumbnails=page.locator('.slides-thumbnail[data-slide-id]');
 const ids=()=>thumbnails.evaluateAll(items=>items.map(el=>el.dataset.slideId));
 const before=await ids();
 assert.equal(before.length,2,'M12 requires the two-slide search fixture');
 assert.equal(new Set(before).size,before.length);
 await thumbnails.first().click();
 assert.equal(await thumbnails.first().getAttribute('aria-current'),'true');
 const layoutIndex=1;
 const layout=await revealControl(page,'#slide-layout-preset');
 await layout.selectOption('two-column');
 await page.waitForFunction(()=>document.querySelector('#slide-canvas')?.textContent?.includes('Second column'));
 const after=await ids();
 assert.equal(after.length,before.length+1,'Layout inserts exactly one slide');
 const inserted=after[layoutIndex];
 assert.ok(inserted&&!before.includes(inserted),'Layout inserts a new slide after the current slide');
 assert.deepEqual(after.filter(id=>id!==inserted),before,'Existing slide order must not change');
 assert.equal(await thumbnails.nth(layoutIndex).getAttribute('aria-current'),'true','Inserted slide must become current');
 await verifyCommandSearch(page,'slide-transition-kind','transitions');
 const transition=page.locator('#slide-transition-kind');assert.equal(await transition.isVisible(),true);
 await transition.selectOption('wipe');
 await page.locator('#slide-transition-direction').selectOption('r');
 await page.locator('#slide-transition-speed').selectOption('slow');
 await page.locator('#slide-transition-all').click();
 await (await revealControl(page,'#slide-present')).click();
 const dialog=page.locator('dialog.slides-presentation');await dialog.waitFor({state:'visible'});
 await dialog.press('Home');await dialog.press('End');
 assert.equal(await dialog.locator('.slides-transition-screen').getAttribute('data-transition'),'wipe');
 await dialog.waitFor({state:'visible'});
 await dialog.press('Escape');await dialog.waitFor({state:'hidden'});
 return {layoutIndex,slideCount:after.length};
}

// Native format readers assign their own IDs on reopen. Verify the exact
// insertion position, all native object types and text, and every transition
// instead of assuming the inserted slide is the last slide in the deck.
export function verifySavedM12Slides(document,{layoutIndex,slideCount}){
 assert.equal(document.kind,'slides');
 assert.equal(document.slides.length,slideCount,'Native slide count must survive save');
 const expectedTransition={kind:'wipe',speed:'slow',direction:'r'};
 for(const [index,slide] of document.slides.entries()){
  assert.deepEqual(slide.transition,expectedTransition,'Native transition on slide '+(index+1));
 }
 const text=slide=>slide.shapes.filter(shape=>shape.type==='text').map(shape=>shape.runs.map(run=>run.text).join(''));
 const inserted=document.slides[layoutIndex];
 assert.deepEqual(inserted.shapes.map(shape=>shape.type),['text','rect','text','text'],'Native editable two-column layout at the insertion index');
 assert.deepEqual(text(inserted),['Presentation title','Content','Second column'],'Native layout text must remain editable');
 assert.deepEqual(document.slides.filter((_,index)=>index!==layoutIndex).map(text),[['Beta keep Beta'],['Beta']],'Original slides retain their text and relative order');
}

