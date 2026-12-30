// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
export async function verifyM53BoundaryCompatibility(page,app,work){
 const file=join(work,'m53-boundary.xlsx'),d=createDocument('sheets','m53-boundary-native'),s=d.sheets[0];
 s.cells['1:1']={value:{kind:'string',value:'29-Feb-2024 6:35 AM'}};
 s.cells['2:1']={value:{kind:'string',value:'a'.repeat(30000)+'Z'}};
 s.cells['3:1']={value:{kind:'number',value:4503599627370497}};
 await writeFile(file,writeSheetsXlsx(d));
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 const go=async at=>{await page.locator('#sheets-address').fill(at);await page.locator('#sheets-address').press('Enter');};
 const type=async(at,source)=>{await go(at);await page.locator('#sheets-formula').fill(source);await page.locator('#sheets-formula').press('Enter');};
 const valid=async(at,want)=>{await go(at);await page.waitForFunction(({at,want})=>{const c=document.querySelector('[data-address="'+at+'"]');if(c?.dataset.calculationState!=='valid')return false;const value=Number(c.textContent.replaceAll(',',''));return want===0?value===0:Math.abs(value-want)<=Math.max(Number.MIN_VALUE,Math.abs(want)*1e-9);},{at,want});};
 await type('B1','=DATEVALUE(A1)');await valid('B1',45351);
 await type('B2','=TIMEVALUE(A1)');await valid('B2',(6*60+35)/1440);
 await type('B3','=SEARCH("?Z",A2)');await valid('B3',30000);
 await type('B4','=ROUND(A3,0)-A3');await valid('B4',0);
 await type('B5','=NUMBERVALUE("1e300"&REPT("%",200))');await valid('B5',1e-100);
 await type('A1',"'1-Mar-2024 12:30 PM");await valid('B1',45352);await valid('B2',12.5/24);
 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{
  const o=openSheetsXlsx(await readFile(file),'m53-boundary-native'),sheet=o.document.sheets[0],cache=new Map(o.cachedValues);
  const value=at=>cache.get(sheet.id+'!'+at).value;
  assert.equal(value('1:2'),45352);assert.equal(value('2:2'),12.5/24);
  assert.equal(value('3:2'),30000);assert.equal(value('4:2'),0);assert.equal(value('5:2'),1e-100);
  assert.equal(sheet.cells['3:1'].value.value,4503599627370497);
  assert.equal(sheet.cells['2:1'].value.value.length,30001);
  saved=true;break;
 }catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Boundary native XLSX save failed');
 await page.waitForFunction(()=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent==='m53-boundary.xlsx'&&document.querySelector('#save')?.disabled===false,null,{timeout:30000});
 await page.locator('.tab[aria-selected=true] .tab-close').click();await page.waitForFunction(()=>!document.querySelector('.tab[aria-selected=true]'));
}
