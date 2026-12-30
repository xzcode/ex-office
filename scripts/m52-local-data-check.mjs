// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {writeFile,readFile,rename} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {openSheetsXlsx,writeSheetsXlsx} from '@office-ex/ooxml';
import {revealControl} from './ribbon-test-controls.mjs';
export async function verifyM52LocalData(page,app,work){
 const file=join(work,'m52-cube-rtd.xlsx'),feedFile=join(work,'m52-market.json');
const cell=value=>({value:{kind:typeof value==='number'?'number':'string',value}});
const publish=async value=>{const tmp=join(work,'producer-next.json');await writeFile(tmp,JSON.stringify({version:1,name:'Market',topicCount:1,entries:[{topics:['Price'],value}]}));await rename(tmp,feedFile);};
 const d=createDocument('sheets','cube-rtd-native'),facts=d.sheets[0];facts.name='Facts';
 for(const [i,row]of [['D:Region','M:Sales'],['East',10],['West',30],['East',20]].entries())for(const [j,v]of row.entries())facts.cells[(i+1)+':'+(j+1)]=cell(v);
 d.sheets.push({id:'cache',name:'Cache',cells:{'1:1':cell('Topic1'),'1:2':cell('Value'),'2:1':cell('Price'),'2:2':cell(5)},rows:{},columns:{},merges:[]},{id:'report',name:'Report',cells:{},rows:{},columns:{},merges:[]});
 d.definedNames=[{name:'EXCUBE_Sales',source:'=Facts!$A$1:$B$4'},{name:'EXRTD_Market',source:'=Cache!$A$1:$B$4'}];
 await writeFile(file,writeSheetsXlsx(d));await publish(12);
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 const tab=async name=>page.locator('.sheet-tabs').getByRole('tab',{name,exact:true}).click();
 await tab('Report');
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const value=async(at,expected)=>{await go(at);await page.waitForFunction(({at,expected})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&c.textContent===expected;},{at,expected});};
 await type('A1','=CUBEMEMBER("EXCUBE_Sales","[Region].&[East]","East region")');
 await type('A2','=CUBEVALUE("EXCUBE_Sales",A1,"[Measures].[Sales]")');
 await type('A3','=CUBESET("EXCUBE_Sales","[Region].Members","All regions",2,"[Measures].[Sales]")');
 await type('A4','=CUBESETCOUNT(A3)');await type('A5','=CUBERANKEDMEMBER("EXCUBE_Sales",A3,1)');
 await type('B1','=RTD("EXOffice.LocalFeed","","Market","Price")');await type('B2','=B1*2');
 await value('A1','East region');await value('A2','30');await value('A4','2');await value('A5','East');await value('B1','5');
 await tab('Facts');await type('B3','100');await tab('Report');await value('A5','West');
 // Actual native file capability; only the file-selection dialog is driven by the harness.
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},feedFile);
 await (await revealControl(page,'#sheet-rtd-toggle')).click();await page.waitForSelector('#sheet-rtd-confirm');
 await page.locator('#sheet-rtd-approve').click();
 await page.waitForFunction(()=>document.querySelector('#sheet-rtd-toggle')?.getAttribute('aria-pressed')==='true');
 await value('B1','12');await value('B2','24');
 await page.locator('#sheets-scroll').focus();
 await publish(44);
 await page.waitForFunction(()=>document.querySelector('[data-address="B1"]')?.textContent==='44',{},{timeout:15000});
 await value('B2','88');
 // Canceling a close must retain the current document, its authorization
 // and live polling. Use the real native confirmation route.
 await app.evaluate(({dialog})=>{
  globalThis.__m54ClosePromptCount=0;
  dialog.showMessageBox=async()=>{globalThis.__m54ClosePromptCount++;return {response:2,checkboxChecked:false};};
 });
 await page.locator('.tab[aria-selected=true] .tab-close').click();
 for(let i=0;i<100;i++){if(await app.evaluate(()=>globalThis.__m54ClosePromptCount===1))break;await new Promise(r=>setTimeout(r,50));}
 assert.equal(await app.evaluate(()=>globalThis.__m54ClosePromptCount),1,'dirty RTD close must ask once');
 await page.locator('#sheets-scroll').focus();await publish(45);
 await page.waitForFunction(()=>document.querySelector('[data-address="B1"]')?.textContent==='45',null,{timeout:15000});
 assert.equal(await page.locator('#sheet-rtd-toggle').getAttribute('aria-pressed'),'true');
 await value('B2','90');
 await publish(44);await page.locator('#sheets-scroll').focus();
 await page.waitForFunction(()=>document.querySelector('[data-address="B1"]')?.textContent==='44',null,{timeout:15000});
 await value('B2','88');
 await app.evaluate(({dialog})=>{delete globalThis.__m54ClosePromptCount;dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});});
 await (await revealControl(page,'#sheet-rtd-toggle')).click();
 await page.waitForFunction(()=>document.querySelector('#sheet-rtd-toggle')?.getAttribute('aria-pressed')==='false');
 await publish(99);await new Promise(r=>setTimeout(r,2600));await value('B1','44');
 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{
  const opened=openSheetsXlsx(await readFile(file),'cube-rtd-native'),report=opened.document.sheets.find(s=>s.name==='Report'),cache=opened.document.sheets.find(s=>s.name==='Cache');
  assert.equal(cache.cells['2:2'].value.value,44);
  assert.equal(new Map(opened.cachedValues).get(report.id+'!1:2').value,44);
  assert.equal(new Map(opened.cachedValues).get(report.id+'!2:2').value,88);
  assert.equal(new Map(opened.cachedValues).get(report.id+'!5:1').value,'West');
  saved=true;break;
 }catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Native CUBE/RTD XLSX save did not complete');

 await page.waitForFunction(()=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent==='m52-cube-rtd.xlsx'&&!document.querySelector('#save')?.disabled);
 await page.locator('.tab[aria-selected=true] .tab-close').click();
 await page.waitForFunction(()=>!document.querySelector('.tab[aria-selected=true]'));
}
