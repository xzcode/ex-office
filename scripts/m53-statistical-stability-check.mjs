// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
export async function verifyM53StatisticalStability(page,app,work){
 const file=join(work,'m53-statistics.xlsx'),d=createDocument('sheets','m53-stat-native'),s=d.sheets[0];
 const x=[0,1,2,3,4,5],z=[0,1,1,0,2,3],y=[4,8,10,10,17,22],offset=2**52,offset2=2**51;
 const put=(r,c,value)=>{s.cells[r+':'+c]={value:{kind:'number',value}};};
 for(let i=0;i<y.length;i++){put(i+1,1,y[i]);put(i+1,2,offset+x[i]);put(i+1,3,offset2+z[i]);}
 put(1,5,offset+6);put(1,6,offset2+4);put(2,5,offset+7);put(2,6,offset2+2);
 await writeFile(file,writeSheetsXlsx(d));
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},file);
 await page.locator('#open').click();await page.waitForSelector('#sheets-scroll');
 const go=async at=>{await page.locator('#sheets-address').fill(at);await page.locator('#sheets-address').press('Enter');};
 const type=async(at,source)=>{await go(at);await page.locator('#sheets-formula').fill(source);await page.locator('#sheets-formula').press('Enter');};
 const valid=async(at,want)=>{await go(at);await page.waitForFunction(({at,want})=>{const c=document.querySelector('[data-address="'+at+'"]');return c?.dataset.calculationState==='valid'&&Math.abs(Number(c.textContent.replaceAll(',',''))-want)<=Math.max(1e-12,Math.abs(want)*1e-9);},{at,want});};
 await type('H1','=TREND(A1:A6,B1:C6,E1:F2)');await valid('H1',26.362676056338028);await valid('H2',23.5);
 await type('I1','=SUM(H1#)');await valid('I1',49.862676056338028);
 await type('H4','=BINOM.INV(100,0.5,1E-20)');await valid('H4',7);
 await type('H5','=NORM.S.INV(1E-300)');await valid('H5',-37.0470962993612);
 await type('H6','=T.INV.2T(1E-40,1)');await valid('H6',6.366197723675814e39);
 await type('E1',String(offset+7));await type('F1',String(offset2+2));await valid('H1',23.5);await valid('I1',47);
 await page.locator('#save').click();
 let saved=false;
 for(let i=0;i<150;i++){try{
  const o=openSheetsXlsx(await readFile(file),'m53-stat-native'),sheet=o.document.sheets[0],cache=new Map(o.cachedValues);
  const value=at=>cache.get(sheet.id+'!'+at).value;
  assert.ok(Math.abs(value('1:8')-23.5)<1e-10);assert.ok(Math.abs(value('2:8')-23.5)<1e-10);assert.ok(Math.abs(value('1:9')-47)<1e-10);
  assert.equal(value('4:8'),7);assert.ok(Math.abs(value('5:8')+37.0470962993612)<1e-10);
  assert.ok(Math.abs(value('6:8')/6.366197723675814e39-1)<1e-10);
  saved=true;break;
 }catch{}await new Promise(r=>setTimeout(r,100));}
 assert.ok(saved,'Statistics native XLSX save failed');
 await page.waitForFunction(()=>document.querySelector('.tab[aria-selected=true] .tab-title')?.textContent==='m53-statistics.xlsx'&&document.querySelector('#save')?.disabled===false,null,{timeout:30000});
 await page.locator('.tab[aria-selected=true] .tab-close').click();
 await page.waitForFunction(()=>!document.querySelector('.tab[aria-selected=true]'));
}

