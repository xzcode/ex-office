// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {BIFF8_FUNCTION_IDS} from '@office-ex/sheets';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const root=process.argv[2],cases=JSON.parse(await readFile(join(root,'cases.json'),'utf8'));
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx'))),o=openSheetsXlsx(bytes,'width-'+system),d=o.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 for(const [i,[source]]of cases.entries())assert.equal(s.cells[(i+1)+':3'].value.source,source);
 s.cells['1:1']={value:{kind:'number',value:21.25}};s.cells['2:1']={value:{kind:'string',value:'Office'}};
 const edited=saveSheetsXlsx(bytes,d);
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
const d=createDocument('sheets','legacy-width'),s=d.sheets[0];
s.cells['1:1']={value:{kind:'number',value:21.25}};s.cells['2:1']={value:{kind:'string',value:'Office'}};
const old=cases.filter(([f])=>Object.hasOwn(BIFF8_FUNCTION_IDS,f.slice(1).split('(')[0]));
for(const [i,[source]]of old.entries())s.cells[(i+1)+':3']={value:{kind:'formula',source}};
await writeFile(join(root,'legacy.xls'),writeLegacyXls(d));
await writeFile(join(root,'legacy-cases.json'),JSON.stringify(old));
await writeFile(join(root,'legacy-ids.json'),JSON.stringify(Object.fromEntries(old.map(([f])=>{const n=f.slice(1).split('(')[0];return [n,BIFF8_FUNCTION_IDS[n]];}))));
