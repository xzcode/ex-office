// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {mkdir,readFile} from 'node:fs/promises';
import {join} from 'node:path';
import {openSlidesPptx} from '@office-ex/ooxml';
import {shapeText} from '@office-ex/slides';
import {revealControl} from './ribbon-test-controls.mjs';

/** Resize the real native window across the thumbnail scrollbar threshold. */
async function verifyThumbnailLayoutStability(page,app){
 const bounds=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].getContentBounds());
 const railStyle=await page.locator('.slides-thumbnails').getAttribute('style');
 async function stableGeometry(){
  const frames=await page.evaluate(async()=>{
   const rail=document.querySelector('.slides-thumbnails'),frames=[];
   for(let i=0;i<24;i++){
    await new Promise(requestAnimationFrame);
    frames.push([rail.clientWidth,rail.clientHeight,...[...rail.children].flatMap(el=>{const b=el.getBoundingClientRect();return [b.x,b.y,b.width,b.height];})]);
   }
   return frames.slice(-12);
  });
  assert.equal(new Set(frames.map(frame=>JSON.stringify(frame))).size,1,'thumbnail bounds must stay stable across frames at the scrollbar threshold');
 }
 try{
  // Measure the narrow, scrollbar-present layout without replacing the
  // production gutter rule, then resize the native window just above it.
  const metrics=await page.evaluate(async()=>{
   const rail=document.querySelector('.slides-thumbnails');rail.style.overflowY='scroll';
   for(let i=0;i<4;i++)await new Promise(requestAnimationFrame);
   const first=rail.firstElementChild.getBoundingClientRect(),last=rail.lastElementChild.getBoundingClientRect(),style=getComputedStyle(rail);
   return {height:rail.clientHeight,contentHeight:last.bottom-first.top+parseFloat(style.paddingTop)+parseFloat(style.paddingBottom)};
  });
  await page.locator('.slides-thumbnails').evaluate((rail,style)=>{if(style===null)rail.removeAttribute('style');else rail.setAttribute('style',style);},railStyle);
  const height=Math.round(bounds.height+Math.ceil(metrics.contentHeight)+2-metrics.height);
  await app.evaluate(({BrowserWindow},height)=>{const win=BrowserWindow.getAllWindows()[0];win.setContentSize(win.getContentBounds().width,height);},height);
  await stableGeometry();
  const second=page.locator('.slides-thumbnail').nth(1);await second.click();assert.equal(await second.getAttribute('aria-current'),'true');
  await (await revealControl(page,'#slide-present')).click();const dialog=page.locator('dialog.slides-presentation');
  await dialog.waitFor({state:'visible'});await dialog.press('ArrowRight');await dialog.press('Escape');await dialog.waitFor({state:'hidden'});
  // A real click must recover after native fullscreen closes. Playwright's
  // normal actionability check remains enabled, including geometric stability.
  await second.click();assert.equal(await second.getAttribute('aria-current'),'true');await stableGeometry();
 }finally{
  await page.locator('.slides-thumbnails').evaluate((rail,style)=>{if(style===null)rail.removeAttribute('style');else rail.setAttribute('style',style);},railStyle);
  await app.evaluate(({BrowserWindow},bounds)=>BrowserWindow.getAllWindows()[0].setContentBounds(bounds),bounds);
 }
}

/** Actual page/shape command ownership, responsive previews and native save. */
export async function verifyM54Slides(page,app,work,captureDir){
 const modifier=process.platform==='darwin'?'Meta':'Control';
 const thumb=()=>page.locator('.slides-thumbnail[aria-current=true]');
 const all=()=>page.locator('.slides-thumbnail');
 const selected=()=>page.locator('#tablist .tab[aria-selected=true]');
 const count=async n=>page.waitForFunction(n=>document.querySelectorAll('.slides-thumbnail').length===n,n);
 const order=()=>all().evaluateAll(nodes=>nodes.map(el=>el.dataset.slideId));
 const initialTabs=await page.locator('#tablist .tab').count();
 const priorRailWidth=await page.evaluate(()=>localStorage.getItem('office-ex.panel.slide-rail'));
 await page.locator('#home').click();await (await revealControl(page,'#new-pptx')).click();await page.locator('#slide-canvas').waitFor();await count(1);
 await (await revealControl(page,'#slide-insert-text')).click();await page.locator('#slide-text-editor').fill('M54 original page');await page.locator('.slides-stage').focus();
 await page.waitForFunction(()=>document.querySelector('#slide-canvas')?.textContent.includes('M54 original page'));
 const originalCanvas=await page.locator('#slide-canvas').elementHandle(),originalThumb=await thumb().elementHandle();
 const originalId=await thumb().getAttribute('data-slide-id');
 assert.equal(await page.locator('.slides-selection-box').count(),1);
 await thumb().click();
 assert.equal(await originalCanvas.evaluate(el=>el.isConnected),true,'reselecting a page retains the mounted scene');
 assert.equal(await page.locator('.slides-selection-box').count(),1,'reselecting a page retains the object selection');
 // A focused page owns Delete and duplicate; neither command targets the
 // previously selected object on that page.
 await thumb().press(modifier+'+d');await count(2);
 assert.equal(await page.locator('#slide-canvas [data-shape-id]').count(),1,'duplicate page does not duplicate the selected object');
 await thumb().press('Delete');await count(1);
 assert.equal(await thumb().getAttribute('data-slide-id'),originalId);
 assert.equal(await originalThumb.evaluate(el=>el.isConnected),true,'other page edits retain the original thumbnail shell');
 assert.equal(await page.locator('#slide-canvas [data-shape-id]').count(),1,'deleting a page does not delete the surviving page object');
 await thumb().press(modifier+'+d');await count(2);
 await page.locator('#slide-canvas [data-shape-id]').dblclick();await page.locator('#slide-text-editor').fill('M54 duplicate page');await page.locator('.slides-stage').focus();
 await page.waitForFunction(()=>document.querySelector('#slide-canvas')?.textContent.includes('M54 duplicate page'));
 await thumb().focus();for(let n=3;n<=8;n++){await thumb().press(modifier+'+d');await count(n);if(n===3)await verifyThumbnailLayoutStability(page,app);}
 assert.equal(await page.locator('.slides-thumbnail[tabindex="0"]').count(),1,'one keyboard tab stop in the page rail');
 await thumb().press('Home');assert.equal(await thumb().getAttribute('data-slide-id'),originalId);
 await thumb().press('End');const lastId=await thumb().getAttribute('data-slide-id');
 assert.notEqual(lastId,originalId);assert.equal(await thumb().evaluate(el=>document.activeElement===el),true);
 const visible=await thumb().evaluate(el=>{const a=el.getBoundingClientRect(),b=el.parentElement.getBoundingClientRect();return a.top>=b.top-1&&a.bottom<=b.bottom+1;});assert.equal(visible,true,'selected offscreen page is revealed inside its rail');
 await thumb().press('PageUp');assert.notEqual(await thumb().getAttribute('data-slide-id'),lastId);
 await thumb().press('PageDown');assert.equal(await thumb().getAttribute('data-slide-id'),lastId);
 // Dispatch native drag events through the real page handlers. The
 // resulting source ordering is asserted again after native PPTX save.
 const beforeDrag=await order(),transfer=await page.evaluateHandle(()=>new DataTransfer());
 await all().first().dispatchEvent('dragstart',{dataTransfer:transfer});
 const dropTarget=all().last(),bounds=await dropTarget.boundingBox();
 await dropTarget.dispatchEvent('dragover',{dataTransfer:transfer,clientY:bounds.y+bounds.height-2});
 assert.equal(await dropTarget.getAttribute('data-drop'),'after');
 await dropTarget.dispatchEvent('drop',{dataTransfer:transfer});await transfer.dispose();
 await page.waitForFunction(id=>[...document.querySelectorAll('.slides-thumbnail')].at(-1)?.dataset.slideId===id,originalId);
 assert.deepEqual(await order(),[...beforeDrag.slice(1),originalId]);
 assert.equal(await thumb().getAttribute('data-slide-id'),originalId);
 // Keyboard context invocation and a source edit invalidate a drag that
 // started on the older revision.
 const staleOrder=await order(),staleTransfer=await page.evaluateHandle(()=>new DataTransfer());
 await all().first().dispatchEvent('dragstart',{dataTransfer:staleTransfer});
 await thumb().press('Shift+F10');await page.locator('.office-context-menu [data-command=slide-hide]').click();
 await page.waitForFunction(()=>document.querySelector('.slides-thumbnail[aria-current=true]')?.dataset.hidden==='true');
 const staleTarget=all().last(),staleBounds=await staleTarget.boundingBox();
 await staleTarget.dispatchEvent('dragover',{dataTransfer:staleTransfer,clientY:staleBounds.y+staleBounds.height-2});
 await staleTarget.dispatchEvent('drop',{dataTransfer:staleTransfer});await staleTransfer.dispose();
 assert.deepEqual(await order(),staleOrder,'a source change cancels a stale reorder');
 await thumb().click({button:'right'});await page.locator('.office-context-menu [data-command=slide-hide]').click();
 await page.waitForFunction(()=>document.querySelector('.slides-thumbnail[aria-current=true]')?.dataset.hidden==='false');
 // The entire preview scales with a narrow rail, instead of cropping the
 // right hand side while retaining a hard-coded 128 px scene scale.
 const splitter=page.locator('[data-splitter=slide-rail]');await splitter.focus();await splitter.press('Home');
 await page.waitForFunction(()=>{const r=document.querySelector('.slides-thumbnails');return r.scrollWidth<=r.clientWidth+1;});
 await page.waitForFunction(()=>{const image=document.querySelector('.slides-thumbnail[aria-current=true] .slides-thumbnail-image'),scene=image?.firstElementChild;return scene&&Math.abs(scene.getBoundingClientRect().width-image.clientWidth)<=1;});
 const filePath=join(work,'m54-slides-navigation.pptx');
 await app.evaluate(({dialog},filePath)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath});dialog.showOpenDialog=async()=>({canceled:false,filePaths:[filePath]});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},filePath);
 await page.locator('#save').click();await page.waitForFunction(()=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent==='m54-slides-navigation.pptx'&&!document.querySelector('#save').disabled);
 const saved=openSlidesPptx(await readFile(filePath),'m54-navigation').document;
 assert.equal(saved.slides.length,8);assert.equal(saved.slides.at(-1).shapes.map(shapeText).join(''),'M54 original page');assert.ok(saved.slides.slice(0,-1).every(slide=>slide.shapes.map(shapeText).join('')==='M54 duplicate page'));
 assert.ok(saved.slides.every(slide=>!slide.hidden&&slide.shapes.length===1));
 // View-only zoom retains the scene and does not dirty the saved file.
 const mountedScene=await page.locator('#slide-canvas').elementHandle();
 const zoom=page.locator('#slide-zoom-range');await zoom.focus();await zoom.press('Home');await zoom.press('ArrowRight');
 await page.waitForFunction(()=>document.querySelector('.slides-stage').dataset.zoom==='0.1');
 assert.equal(await page.locator('#slide-zoom-value').textContent(),'10%');
 await zoom.press('End');await page.waitForFunction(()=>document.querySelector('.slides-stage').dataset.zoom==='4');
 await page.locator('#slide-zoom-fit').click();await page.waitForFunction(()=>document.querySelector('#slide-zoom-fit').getAttribute('aria-pressed')==='true');
 assert.equal(await mountedScene.evaluate(el=>el.isConnected),true);
 assert.equal(await selected().locator('.tab-title').textContent(),'m54-slides-navigation.pptx');
 if(captureDir){await mkdir(captureDir,{recursive:true});await page.screenshot({path:join(captureDir,'slides-page-navigation.jpg'),type:'jpeg',quality:88});}
 await selected().locator('.tab-close').click();await page.waitForFunction(n=>document.querySelectorAll('#tablist .tab').length===n,initialTabs);
 await page.locator('#open').click();await count(8);await thumb().focus();await thumb().press('End');
 await page.waitForFunction(()=>document.querySelector('#slide-canvas')?.textContent.includes('M54 original page'));
 await selected().locator('.tab-close').click();await page.waitForFunction(n=>document.querySelectorAll('#tablist .tab').length===n,initialTabs);
 await page.evaluate(value=>{if(value===null)localStorage.removeItem('office-ex.panel.slide-rail');else localStorage.setItem('office-ex.panel.slide-rail',value);},priorRailWidth);
}
