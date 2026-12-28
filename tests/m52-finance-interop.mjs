// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {BIFF8_FUNCTION_IDS,formulaFromXlsx} from '@office-ex/sheets';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const root=process.argv[2],cases=JSON.parse(await readFile(join(root,'cases.json'),'utf8'));
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx'))),o=openSheetsXlsx(bytes,'bond-'+system),d=o.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);
 for(const [i,[f]]of cases.entries())assert.equal(s.cells[(i+1)+':5'].value.source,formulaFromXlsx(f));
 assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 s.cells['1:1']={value:{kind:'number',value:.065}};
 const edited=saveSheetsXlsx(bytes,d);
 const reopened=openSheetsXlsx(edited,d.documentId),cache=new Map(reopened.cachedValues);
 for(const [i,[f,_,expected]]of cases.entries()){
  const v=cache.get(s.id+'!'+(i+1)+':5'),e=typeof expected==='object'?expected[system]:expected;
  assert.ok(v?.kind==='number'&&Math.abs(v.value-e)<=Math.max(1e-10,Math.abs(e)*2e-9),f+': '+JSON.stringify(v));
 }
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
const d=createDocument('sheets','finance-legacy'),s=d.sheets[0];
s.cells['1:1']={value:{kind:'formula',source:'=VDB(2400,300,120,6,18)'}};
await writeFile(join(root,'legacy.xls'),writeLegacyXls(d));
assert.equal(BIFF8_FUNCTION_IDS.VDB,222);
