// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join,resolve} from 'node:path';
import {createDocument} from '@office-ex/core';
import {openSheetsXlsx,saveSheetsXlsx,writeSheetsXlsx} from '@office-ex/ooxml';
const root=resolve(process.argv[2]);
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'independent-'+system+'.xlsx'))),source=openSheetsXlsx(bytes,'arrays-'+system,'Independent arrays');
 assert.equal(source.document.dateSystem,system);const sheet=source.document.sheets[0];
 assert.equal(sheet.cells['1:1'].value.source,'=SEQUENCE(J1,2)');assert.equal(sheet.cells['1:6'].value.source,'=LAMBDA(x,x*2)(3)');assert.equal(sheet.cells['3:6'].value.source,'=LET(x,2,x+1)');assert.equal(sheet.cells['1:8'].value.source,'=SUM(A1#)');
 assert.equal(sheet.cells['3:1'],undefined);assert.equal(sheet.cells['2:2'].value.kind,'blank');assert.equal(sheet.cells['2:2'].style.bold,true);
 assert.deepEqual(saveSheetsXlsx(bytes,source.document),bytes);sheet.cells['1:10']={value:{kind:'number',value:2}};
 await writeFile(join(root,'edited-'+system+'.xlsx'),saveSheetsXlsx(bytes,source.document));
}
const doc=createDocument('sheets','dynamic-native-export'),sheet=doc.sheets[0];
for(const [key,source]of Object.entries({'1:1':'=SEQUENCE(2,3)','1:5':'=FILTER({1;2;3;4},{FALSE;FALSE;TRUE;TRUE})','1:7':'=LAMBDA(x,x*2)(3)','3:7':'=LET(x,2,x+1)','1:10':'=FILTER({1;2},{FALSE;FALSE})','3:10':'=SEQUENCE(2)'}))sheet.cells[key]={value:{kind:'formula',source}};
sheet.cells['4:10']={value:{kind:'number',value:99}};
await writeFile(join(root,'exported.xlsx'),writeSheetsXlsx(doc));
