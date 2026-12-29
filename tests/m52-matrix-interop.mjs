// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {BIFF8_FUNCTION_IDS} from '@office-ex/sheets';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const root=process.argv[2];
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx')));
 const o=openSheetsXlsx(bytes,'matrix-'+system),d=o.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);
 const cases={'1:10':'=MDETERM(A1:B2)','3:10':'=MINVERSE(A1:B2)','6:10':'=MMULT(A1:B2,C1:C2)','9:10':'=MUNIT(2)','12:10':'=FREQUENCY(E1:E5,F1:F2)','16:10':'=LINEST(H1:H4,G1:G4)','18:10':'=LOGEST(I1:I4,G1:G4)','20:10':'=TREND(H1:H4,G1:G4,{5;6})','23:10':'=GROWTH(I1:I4,G1:G4,{5;6})'};
 for(const [k,f]of Object.entries(cases))assert.equal(s.cells[k]?.value.source,f,k);
 assert.equal(s.cells['7:10'],undefined,'derived matrix cells must not become source data');
 assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 s.cells['1:3']={value:{kind:'number',value:6}};
 s.cells['5:5']={value:{kind:'number',value:1}};
 const edited=saveSheetsXlsx(bytes,d);
 assert.deepEqual(openOpc(bytes).parts.get('xl/metadata.xml'),openOpc(edited).parts.get('xl/metadata.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
const doc=createDocument('sheets','matrix-legacy'),s=doc.sheets[0];
for(const [key,value]of Object.entries({'1:1':1,'1:2':2,'2:1':3,'2:2':4}))s.cells[key]={value:{kind:'number',value}};
s.cells['1:4']={value:{kind:'formula',source:'=MDETERM(A1:B2)'}};
await writeFile(join(root,'legacy.xls'),writeLegacyXls(doc));
assert.equal(BIFF8_FUNCTION_IDS.MDETERM,163);
