// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {BIFF8_FUNCTION_IDS,formulaFromXlsx} from '@office-ex/sheets';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {M52_NAMES} from '../packages/sheets/src/m52-catalog.js';
const root=process.argv[2],cases=JSON.parse(await readFile(join(root,'cases.json'),'utf8'));
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx'))),o=openSheetsXlsx(bytes,'m52-'+system),d=o.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);
 for(const [i,[formula]]of cases.entries())assert.equal(s.cells[(i+1)+':20'].value.source,formulaFromXlsx(formula));
 assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 s.cells['3:6']={value:{kind:'number',value:.2}};s.cells['4:6']={value:{kind:'number',value:.3}};
 const edited=saveSheetsXlsx(bytes,d),reopened=openSheetsXlsx(edited,d.documentId),cache=new Map(reopened.cachedValues);
 for(const [i,[f,v]]of cases.entries()){const n=cache.get(s.id+'!'+(i+1)+':20');assert.ok(n?.kind==='number'&&Math.abs(n.value-v)<=Math.max(1e-12,Math.abs(v)*2e-9),f+': '+JSON.stringify(n));}
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
 if(system==='1900'){
  const ids=Object.fromEntries(M52_NAMES.filter(n=>Object.hasOwn(BIFF8_FUNCTION_IDS,n)).map(n=>[n,BIFF8_FUNCTION_IDS[n]]));
  assert.equal(Object.keys(ids).length,6);
  const legacy=createDocument('sheets','m52-legacy'),sh=legacy.sheets[0];
  for(const [k,c]of Object.entries(s.cells))if(c.value.kind!=='formula')sh.cells[k]={value:c.value};
  const old=cases.filter(([f])=>Object.hasOwn(ids,f.slice(1).split('(')[0]));
  for(const [i,[f]]of old.entries())sh.cells[(i+1)+':20']={value:{kind:'formula',source:f}};
  await writeFile(join(root,'legacy.xls'),writeLegacyXls(legacy));
  await writeFile(join(root,'legacy-cases.json'),JSON.stringify(old));await writeFile(join(root,'ids.json'),JSON.stringify(ids));
 }
}
