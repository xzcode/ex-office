// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {BIFF8_FUNCTION_IDS,formulaFromXlsx} from '@office-ex/sheets';
import {M37_NAMES} from '../packages/sheets/src/m37-catalog.ts';
import {openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const root=process.argv[2],expected=JSON.parse(await readFile(join(root,'expected.json'),'utf8'));
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx')));
 const opened=openSheetsXlsx(bytes,'m37-independent'),s=opened.document.sheets[0];
 assert.equal(opened.document.dateSystem,system);
 for(const [key,source]of Object.entries(expected))assert.equal(s.cells[key]?.value.source,formulaFromXlsx(source),key);
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 s.cells['1:1']={value:{kind:'number',value:4}};
 await writeFile(join(root,'edited-'+system+'.xlsx'),saveSheetsXlsx(bytes,opened.document));
}
const legacy=createDocument('sheets','m37-independent-biff8'),s=legacy.sheets[0];
for(const [i,v] of [1,2,3,4,5].entries()){
 s.cells[(i+1)+':1']={value:{kind:'number',value:v}};
 s.cells[(i+1)+':2']={value:{kind:'number',value:2*v}};
}
for(const [i,source]of ['=PI()','=PMT(0,4,100)','=NPV(0,A1:A5)','=CORREL(A1:A5,B1:B5)','=PERCENTILE(A1:A5,0.25)','=FACT(5)'].entries())
 s.cells[(i+1)+':4']={value:{kind:'formula',source}};
await writeFile(join(root,'native.xls'),writeLegacyXls(legacy));
await writeFile(join(root,'biff8-ids.json'),JSON.stringify(Object.fromEntries(M37_NAMES.filter(n=>Object.hasOwn(BIFF8_FUNCTION_IDS,n)).map(n=>[n,BIFF8_FUNCTION_IDS[n]]))));
