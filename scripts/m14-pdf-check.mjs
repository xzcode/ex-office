// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import {join} from 'node:path';

/** Real isolated export and PDF reader after deferred engine/resource loading.
 * The caller uses a tabbed test profile, not a changed application default. */
export async function verifyM14Pdf(page,app,work){
 const errors=[];const onError=e=>errors.push(String(e));page.on('pageerror',onError);
 const path=join(work,'m14-deferred.pdf'),sentence='Deferred local PDF engine';
 try{
  // Export a native document through the real main-owned print sandbox.
  await page.locator('#new-docx').click();
  await page.locator('#writer-page-input').waitFor({state:'visible'});
  await page.locator('#writer-page-input').focus();
  await page.keyboard.insertText(sentence);
  await app.evaluate(({dialog},file)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath:file});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});dialog.showOpenDialog=async()=>({canceled:false,filePaths:[file]});},path);
  await page.locator('#export-pdf').click();
  let bytes;const deadline=Date.now()+45000;
  while(Date.now()<deadline){
   try{const data=await readFile(path);if(data.length>8&&data.subarray(0,5).toString()==='%PDF-'){bytes=data;break;}}catch{}
   await new Promise(r=>setTimeout(r,100));
  }
  assert.ok(bytes,'Isolated PDF export must produce a native PDF');
  await page.waitForFunction(()=>!document.querySelector('#export-pdf')?.disabled);
  await page.locator('.tab[aria-selected=true] .tab-close').click();
  await page.waitForFunction(()=>!document.querySelector('.tab[aria-selected=true]'));
  // Build metadata separately verifies the literal dynamic import and absence of embedded PDF.js.
  await page.locator('#open').click();await page.waitForSelector('#pdf-workspace[data-loaded=true]',{timeout:30000});
  assert.equal(await page.locator('#pdf-workspace').getAttribute('data-pages'),'1');
  await page.locator('#pdf-search').fill(sentence);await page.locator('#pdf-find').click();await page.waitForSelector('.pdf-match-current',{timeout:30000});
  const denied=await page.evaluate(async()=>{const requests=await Promise.allSettled([fetch('https://example.invalid/m14'),fetch('file:///etc/passwd')]);return requests.every(r=>r.status==='rejected');});
  assert.equal(denied,true);
  await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(()=>!document.querySelector('.tab[aria-selected=true]'));
  assert.deepEqual(errors,[]);
  console.log('PASS deferred local PDF engine: isolated native export, open/search, network isolation and close');
 }finally{page.off('pageerror',onError);}
}
