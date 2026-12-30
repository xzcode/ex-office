// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
export async function verifyM53NumericalStability(page,app,work){
 const file=join(work,'m53-precision.xlsx');
 const d=createDocument('sheets','m53-native'),s=d.sheets[0];
 for(const [i,v]of [1e15,1e15+1,1e15+2,1e15+3].entries())s.cells[(i+1)+':1']={value:{kind:'number',value:v}};
 for(const [i,v]of [1e16,1,-1e16].entries())s.cells[(i+1)+':2']={value:{kind:'number',value:v}};
 await writeFile(file,writeSheetsXlsx(d));
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 const go=async at=>{await page.locator('#sheets-address').fill(at);await page.locator('#sheets-address').press('Enter');};
 const type=async(at,source)=>{await go(at);await page.locator('#sheets-formula').fill(source);await page.locator('#sheets-formula').press('Enter');};
 const valid=async(at,want)=>{await go(at);await page.waitForFunction(({at,want})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&Math.abs(Number(c.textContent.replaceAll(',',''))-want)<=Math.max(1e-12,Math.abs(want)*1e-10);},{at,want});};
 await type('D1','=SUM(B1:B3)');await valid('D1',1);
 await type('D2','=VAR(A1:A4)');await valid('D2',5/3);
 await type('B2','7');await valid('D1',7);
 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{const o=openSheetsXlsx(await readFile(file),'m53-native'),sheet=o.document.sheets[0],cache=new Map(o.cachedValues);assert.equal(cache.get(sheet.id+'!1:4').value,7);assert.ok(Math.abs(cache.get(sheet.id+'!2:4').value-5/3)<1e-14);saved=true;break;}catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Precision worksheet native XLSX save failed');
 // Disk commit can precede completion of the renderer's save handshake.
 // Require the clean tab title and enabled Save button before closing.
 await page.waitForFunction(()=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent==='m53-precision.xlsx'&&document.querySelector('#save')?.disabled===false,null,{timeout:30000});
 await page.locator('.tab[aria-selected=true] .tab-close').click();
 await page.waitForFunction(()=>!document.querySelector('.tab[aria-selected=true]'));
}
