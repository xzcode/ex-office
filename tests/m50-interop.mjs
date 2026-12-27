// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {BIFF8_FUNCTION_IDS,formulaFromXlsx} from '@office-ex/sheets';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {M50_NAMES} from '../packages/sheets/src/m50-catalog.js';
const root=process.argv[2],cases=JSON.parse(await readFile(join(root,'cases.json'),'utf8'));
assert.equal(new Set(cases.map(([f])=>formulaFromXlsx(f).slice(1).split('(')[0])).size,36);
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx'))),opened=openSheetsXlsx(bytes,'m50-'+system),d=opened.document,sh=d.sheets[0];
 assert.equal(d.dateSystem,system);
 for(const [i,[f]]of cases.entries())assert.equal(sh.cells[(i+1)+':3'].value.source,formulaFromXlsx(f));
 assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 sh.cells['1:1']={value:{kind:'number',value:0.5}};
 const edited=saveSheetsXlsx(bytes,d),reopened=openSheetsXlsx(edited,d.documentId),cache=new Map(reopened.cachedValues);
 for(const [i,[f,e]]of cases.entries()){const v=cache.get(sh.id+'!'+(i+1)+':3');assert.ok(v?.kind==='number'&&Math.abs(v.value-e)<=Math.max(1e-12,Math.abs(e)*2e-9),f+': '+JSON.stringify(v));}
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
const ids=Object.fromEntries(M50_NAMES.filter(n=>Object.hasOwn(BIFF8_FUNCTION_IDS,n)).map(n=>[n,BIFF8_FUNCTION_IDS[n]]));
assert.equal(Object.keys(ids).length,10);
const legacy=createDocument('sheets','m50-legacy'),sh=legacy.sheets[0];
sh.cells['1:1']={value:{kind:'number',value:.5}};
const old=cases.filter(([f])=>Object.hasOwn(ids,f.slice(1).split('(')[0]));
for(const [i,[f]]of old.entries())sh.cells[(i+1)+':3']={value:{kind:'formula',source:f}};
await writeFile(join(root,'legacy.xls'),writeLegacyXls(legacy));
await writeFile(join(root,'legacy-cases.json'),JSON.stringify(old));
await writeFile(join(root,'ids.json'),JSON.stringify(ids));
