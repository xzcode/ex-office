// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,mkdir} from 'node:fs/promises';
import {join} from 'node:path';
import {openSheetsXlsx} from '@office-ex/ooxml';

export async function verifyM54Sheets(page,app,work,captureDir){
 const oldSize=await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].getSize());
 await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].setSize(880,640));
 await page.locator('#home').click();await page.locator('#new-xlsx').click();await page.locator('#sheets-scroll').waitFor();
 const documentTab=await page.locator('.tab[aria-selected=true]').getAttribute('data-tab-id');
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');await page.waitForFunction(at=>document.querySelector('#sheets-address')?.value===at,at);};
 const type=async(at,value)=>{await go(at);await formula.fill(value);await formula.press('Enter');};
 const cell=async(at,value)=>{await go(at);await page.waitForFunction(({at,value})=>document.querySelector('[data-address="'+at+'"]')?.textContent===value,{at,value});};
 const view=()=>page.locator('#sheets-scroll').evaluate(el=>({top:el.scrollTop,left:el.scrollLeft,address:document.querySelector('#sheets-address').value}));
 const active=page.locator('.sheet-tabs [aria-selected=true]');
 const first=await active.getAttribute('data-sheet-id'),firstName=await active.textContent();
 await type('A1','9');await go('Z120');
 const original=await page.locator('#sheets-scroll').elementHandle(),firstView=await view();
 await active.click();assert.equal(await original.evaluate(el=>el.isConnected),true,'active worksheet click must not remount');assert.deepEqual(await view(),firstView,'active worksheet click must preserve selection and scroll');
 await page.locator('#sheet-add').click();await page.waitForFunction(id=>document.querySelector('#sheets-workspace')?.dataset.sheetId!==id,first);
 const second=await active.getAttribute('data-sheet-id'),secondName=await active.textContent();
 await type('A1','3');await go('C40');const secondView=await view();
 await page.locator('#sheet-switcher').selectOption(first);await page.waitForFunction(()=>document.querySelector('#sheets-address')?.value==='Z120');assert.deepEqual(await view(),firstView);
 await page.locator('#sheets-scroll').press('Control+PageDown');await page.waitForFunction(()=>document.querySelector('#sheets-address')?.value==='C40');assert.deepEqual(await view(),secondView);
 await page.locator('#sheets-scroll').press('Control+PageUp');await page.waitForFunction(()=>document.querySelector('#sheets-address')?.value==='Z120');assert.equal(await active.getAttribute('data-sheet-id'),first);
 // Overflowing worksheet navigation leaves Add and the all-sheets picker reachable.
 for(let i=0;i<14;i++){const count=await page.locator('.sheet-tabs [role=tab]').count();await page.locator('#sheet-add').click();await page.waitForFunction(count=>document.querySelectorAll('.sheet-tabs [role=tab]').length===count+1,count);}
 assert.equal(await page.locator('.sheet-tabs [role=tab]').count(),16);
 assert.equal(await page.locator('.sheet-tabs').evaluate(el=>el.scrollWidth>el.clientWidth),true);
 assert.equal(await page.locator('#sheet-add').isVisible(),true);
 const addBox=await page.locator('#sheet-add').boundingBox();assert.ok(addBox&&addBox.x>=0&&addBox.x+addBox.width<=880,'Add remains in viewport');
 await page.locator('#sheet-switcher').selectOption(second);await page.waitForFunction(()=>document.querySelector('#sheets-address')?.value==='C40');
 await go('B1');await formula.fill('=A1+7');
 await formula.evaluate(el=>el.setSelectionRange(3,3));await formula.press('F4');assert.equal(await formula.inputValue(),'=$A$1+7','reference cycling works in multiline-capable bar');
 const draft=await formula.inputValue(),selection=await formula.evaluate(el=>[el.selectionStart,el.selectionEnd]),input=await formula.elementHandle();
 await page.locator('#sheets-formula-expand').click();assert.equal(await page.locator('#sheets-formula-expand').getAttribute('aria-expanded'),'true');assert.equal(await input.evaluate(el=>el.isConnected),true);assert.equal(await formula.inputValue(),draft);assert.deepEqual(await formula.evaluate(el=>[el.selectionStart,el.selectionEnd]),selection);
 await active.click();assert.equal(await formula.inputValue(),draft);assert.equal(await page.locator('[data-address=B1]').textContent(),'','expanding and active-tab click must not commit');
 await page.locator('#sheets-formula-cancel').click();assert.equal(await formula.inputValue(),'');assert.equal(await page.locator('[data-address=B1]').textContent(),'');
 assert.equal(await page.locator('#sheets-formula-cancel').isDisabled(),true);
 // F2's one-line editor hands draft ownership to the formula bar before multiline input.
 await page.locator('#sheets-scroll').press('F2');await page.locator('#sheets-cell-editor').fill('=SUM(A1,7)');
 await formula.click();await formula.evaluate(el=>el.setSelectionRange(8,8));await formula.press('Alt+Enter');
 assert.equal(await formula.inputValue(),'=SUM(A1,\n7)');assert.equal(await page.locator('#sheets-cell-editor').isVisible(),false);
 await page.locator('#sheets-formula-accept').click();await cell('B1','10');
 await page.locator('#sheets-scroll').press('F2');assert.equal(await formula.inputValue(),'=SUM(A1,\n7)');assert.equal(await page.evaluate(()=>document.activeElement?.id),'sheets-formula');await page.locator('#sheets-formula-cancel').click();await cell('B1','10');
 assert.equal(await page.locator('#sheets-formula-expand').getAttribute('aria-expanded'),'true','expanded preference survives edits');
 const cross="='"+firstName.replaceAll("'","''")+"'!A1+A1";await type('B2',cross);await cell('B2','12');
 await formula.fill('999');await page.locator('#sheets-formula-cancel').click();await cell('B2','12');assert.equal(await formula.inputValue(),cross);
 await formula.focus();await formula.press('Control+Shift+U');assert.equal(await page.locator('#sheets-formula-expand').getAttribute('aria-expanded'),'false');
 await formula.press('Control+Shift+U');assert.equal(await page.locator('#sheets-formula-expand').getAttribute('aria-expanded'),'true');
 if(captureDir){await mkdir(captureDir,{recursive:true});await page.screenshot({path:join(captureDir,'sheets-formula-navigation.jpg'),type:'jpeg',quality:88});}
 const file=join(work,'m54-sheets-polish.xlsx');await app.evaluate(({dialog},filePath)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath});},file);await page.locator('#save').click();
 await page.waitForFunction(()=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent==='m54-sheets-polish.xlsx'&&!document.querySelector('#save')?.disabled);
 const opened=openSheetsXlsx(await readFile(file),'m54-sheets-polish'),saved=opened.document.sheets.find(s=>s.name===secondName),values=new Map(opened.cachedValues);
 assert.equal(opened.document.sheets.length,16);assert.equal(saved.cells['1:2'].value.source,'=SUM(A1,\n7)');assert.equal(saved.cells['2:2'].value.source,cross);assert.equal(values.get(saved.id+'!1:2').value,10);assert.equal(values.get(saved.id+'!2:2').value,12);
 await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(id=>![...document.querySelectorAll('#tablist .tab')].some(tab=>tab.dataset.tabId===id),documentTab);
 await app.evaluate(({BrowserWindow},size)=>BrowserWindow.getAllWindows()[0].setSize(...size),oldSize);
}
