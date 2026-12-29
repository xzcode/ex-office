// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
const root=process.argv[2],cases=JSON.parse(await readFile(join(root,'cases.json'),'utf8'));
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx'))),o=openSheetsXlsx(bytes,'odd-'+system),d=o.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 for(const [i,[source]]of cases.entries())assert.equal(s.cells[(i+1)+':3'].value.source,source);
 assert.equal(s.cells['9:3'].value.source,'=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(A2,)');
 s.cells['1:1']={value:{kind:'number',value:.0625}};s.cells['2:1']={value:{kind:'number',value:7}};
 const edited=saveSheetsXlsx(bytes,d);
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
