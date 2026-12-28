// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
const root=process.argv[2];
for(const system of ['1900','1904']){
 const source=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx')));
 const opened=openSheetsXlsx(source,'engineering-'+system),d=opened.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);assert.deepEqual(saveSheetsXlsx(source,d),source);
 assert.equal(s.cells['5:2'].value.source,'=FORMULATEXT(B1)');
 assert.equal(s.cells['7:2'].value.source,'=RANDARRAY(2,2,1,10,TRUE)');
 assert.equal(s.cells['8:3'],undefined);
 s.cells['1:1']={value:{kind:'number',value:2.5}};
 const edited=saveSheetsXlsx(source,d);
 assert.deepEqual(openOpc(source).parts.get('xl/metadata.xml'),openOpc(edited).parts.get('xl/metadata.xml'));
 assert.deepEqual(openOpc(source).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
