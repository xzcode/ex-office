// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {writeFile,readFile,mkdir} from 'node:fs/promises';
import {join} from 'node:path';
import {openWriterDocx} from '@office-ex/ooxml';
import {styledFixture} from '../tests/writer-styled-fixture.js';
import {revealControl} from './ribbon-test-controls.mjs';

/** Actual source document, rendered controls, keyboard selection, save and readback. */
export async function verifyM54Writer(page,app,work,captureDir){
 const inputFile=join(work,'m54-writer-source.docx'),outputFile=join(work,'m54-writer-saved.docx'),source=styledFixture();
 const originalTabs=await page.locator('#tablist .tab').count();await writeFile(inputFile,source);
 await app.evaluate(({dialog},p)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[p.inputFile]});dialog.showSaveDialog=async()=>({canceled:false,filePath:p.outputFile});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},{inputFile,outputFile});
 await page.locator('#open').click();await page.locator('#writer-page-input').waitFor();
 const editor=page.locator('#writer-page-input'),workspace=page.locator('.writer-native-workspace'),gallery=page.locator('#writer-style-gallery-dialog');
 await editor.focus();await editor.press('Control+a');
 assert.equal(await page.locator('#writer-paragraph-style').inputValue(),'','Mixed paragraph styles must not report a uniform style');
 const before=await workspace.getAttribute('data-revision');
 await (await revealControl(page,'#writer-style-gallery')).click();await gallery.waitFor();
 await page.locator('#writer-style-gallery-search').fill('Head');assert.equal(await gallery.locator('.writer-style-gallery-item').count(),1);
 assert.ok(await gallery.locator('.writer-style-gallery-preview').evaluate(el=>parseFloat(getComputedStyle(el).fontSize)>20),'Gallery renders named style typography');
 await page.locator('#writer-style-gallery-search').press('Escape');await gallery.waitFor({state:'hidden'});
 // The queued close callback removes the gallery and restores the range;
 // visibility alone does not establish that selection restoration has run.
 await gallery.waitFor({state:'detached',timeout:10000});
 await page.waitForFunction(()=>document.activeElement===document.querySelector('#writer-page-input'),null,{timeout:10000});
 assert.equal(await workspace.getAttribute('data-revision'),before,'Cancel must not change the document');assert.equal(await editor.evaluate(el=>document.activeElement===el),true,'Cancel restores the original editing selection');
 await (await revealControl(page,'#writer-style-gallery')).click();await gallery.waitFor();
 await page.locator('#writer-style-gallery-search').fill('Normal');await page.locator('#writer-style-gallery-search').press('ArrowDown');
 assert.equal(await page.evaluate(()=>document.activeElement?.getAttribute('data-style-id')),'Normal');
 if(captureDir){await mkdir(captureDir,{recursive:true});await page.screenshot({path:join(captureDir,'writer-style-gallery.jpg'),type:'jpeg',quality:88});}
 await page.keyboard.press('Enter');await gallery.waitFor({state:'hidden'});
 await page.waitForFunction(()=>document.querySelector('#writer-paragraph-style')?.value==='Normal');
 await page.locator('#undo').click();await page.waitForFunction(()=>document.querySelector('#writer-paragraph-style')?.value==='');
 await page.locator('#redo').click();await page.waitForFunction(()=>document.querySelector('#writer-paragraph-style')?.value==='Normal');
 await (await revealControl(page,'#writer-heading-level')).selectOption('0');
 await page.locator('#writer-outline-toggle').click();const headings=page.locator('#writer-outline-list [data-heading-id]');await headings.first().waitFor();assert.equal(await headings.count(),2);
 const firstThumb=await page.locator('[data-writer-page="0"]').elementHandle(),secondHeading=await headings.last().elementHandle();
 await headings.first().focus();await headings.first().press('End');assert.equal(await secondHeading.evaluate(el=>document.activeElement===el),true);
 await page.keyboard.press('Enter');await editor.press('End');await editor.press('ArrowLeft');await editor.press('ArrowRight');await editor.press('Period');
 await page.waitForFunction(()=>document.querySelector('#writer-native-page')?.textContent?.includes('Second paragraph.'));
 assert.equal(await firstThumb.evaluate(el=>el.isConnected&&el===document.querySelector('[data-writer-page="0"]')),true,'Typing retains page navigation DOM');
 assert.equal(await secondHeading.evaluate(el=>el.isConnected&&el.textContent==='Second paragraph.'),true,'Typing updates the same outline item');
 await (await revealControl(page,'#writer-page-break')).click();await page.waitForFunction(()=>Number(document.querySelector('.writer-native-workspace')?.dataset.pages)>=2);
 await page.locator('#writer-pages-toggle').click();assert.equal(await page.locator('#writer-pages-toggle').getAttribute('aria-selected'),'true');
 const thumbs=page.locator('.writer-page-thumb');await thumbs.first().focus();await thumbs.first().press('End');assert.equal(await thumbs.last().evaluate(el=>document.activeElement===el),true);
 await page.keyboard.press('Enter');assert.equal(await page.locator('#writer-go-page').inputValue(),String(await thumbs.count()));
 await page.locator('#writer-pages-toggle').focus();await page.locator('#writer-pages-toggle').press('ArrowRight');assert.equal(await page.locator('#writer-outline-toggle').getAttribute('aria-selected'),'true');
 await page.locator('#save-as').click();await page.waitForFunction(()=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent==='m54-writer-saved.docx'&&!document.querySelector('#save')?.disabled);
 assert.deepEqual(await readFile(inputFile),Buffer.from(source),'Save As preserves the imported source');
 const doc=openWriterDocx(await readFile(outputFile),'m54-readback','Saved').document;
 const paragraphs=doc.sections.flatMap(s=>s.blocks.filter(b=>b.type==='paragraph'));
 assert.ok(paragraphs.some(p=>p.runs.map(r=>r.type==='text'?r.text:'').join('')==='Second paragraph.'));
 assert.ok(paragraphs.filter(p=>p.runs.some(r=>r.type==='text'&&r.text)).every(p=>p.styleId==='Normal'),'Gallery applies the same named style across the retained multi-paragraph selection');
 await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(n=>document.querySelectorAll('#tablist .tab').length===n,originalTabs);
}
