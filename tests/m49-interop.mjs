// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
const root=process.argv[2],formulas=['=INDIRECT(B1)','=SUM(OFFSET(A1,1,0,2,1))','=INDIRECT("R[-2]C1",FALSE)','=NOW()','=TODAY()','=RAND()','=RANDBETWEEN(-2,2)','=C5+1'];
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx'))),o=openSheetsXlsx(bytes,'m49-'+system),d=o.document,sh=d.sheets[0];
 assert.equal(d.dateSystem,system);
 for(const [i,source]of formulas.entries())assert.equal(sh.cells[(i+1)+':3'].value.source,source);
 assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 sh.cells['1:2']={value:{kind:'string',value:'A3'}};
 sh.cells['3:1']={value:{kind:'number',value:300}};
 const edited=saveSheetsXlsx(bytes,d),reopened=openSheetsXlsx(edited,d.documentId),cache=new Map(reopened.cachedValues);
 const values=formulas.map((_,i)=>cache.get(sh.id+'!'+(i+1)+':3'));
 assert.ok(values.every(v=>v?.kind==='number'));
 const n=values.map(v=>v.value);
 assert.deepEqual(n.slice(0,3),[300,320,10]);
 assert.ok(n[3]>=n[4]&&n[3]<n[4]+1);assert.equal(n[4],Math.floor(n[4]));
 assert.ok(n[5]>=0&&n[5]<1);assert.ok(Number.isInteger(n[6])&&n[6]>=-2&&n[6]<=2);assert.equal(n[7],n[4]+1);
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
