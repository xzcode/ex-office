// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join,resolve} from 'node:path';
import {createDocument} from '@office-ex/core';
import {openSheetsXlsx,saveSheetsXlsx,writeSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const root=resolve(process.argv[2]);
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'independent-'+system+'.xlsx')));
 const source=openSheetsXlsx(bytes,'m31-'+system,'Formula interoperability');
 assert.equal(source.document.dateSystem,system);
 assert.equal(source.document.sheets[0].cells['1:4'].value.source,'=IFNA(XLOOKUP(20,A1:A3,B1:B3),-1)');
 assert.deepEqual(saveSheetsXlsx(bytes,source.document),bytes);
 source.document.sheets[0].cells['2:2']={value:{kind:'number',value:250}};
 await writeFile(join(root,'edited-'+system+'.xlsx'),saveSheetsXlsx(bytes,source.document));
 const legacy=createDocument('sheets','m31-legacy-'+system);legacy.dateSystem=system;
 const expressions=['=DATE(1904,1,2)','=YEAR(A1)','=LEN("中文 Excel")','=ROUND(-1.475,2)','=COUNTIF(B1:B3,">15")','=SUMIF(B1:B3,">15",C1:C3)','=CHOOSE(2,10,20)','=ERROR.TYPE(#REF!)','=TRUE()','=NA()'];
 expressions.forEach((expression,i)=>{legacy.sheets[0].cells[(i+1)+':1']={value:{kind:'formula',source:expression}};});
 [10,20,30].forEach((value,i)=>{legacy.sheets[0].cells[(i+1)+':2']={value:{kind:'number',value}};legacy.sheets[0].cells[(i+1)+':3']={value:{kind:'number',value:value*10}};});
 await writeFile(join(root,'legacy-'+system+'.xls'),writeLegacyXls(legacy));
 await writeFile(join(root,'legacy-'+system+'.xlsx'),writeSheetsXlsx(legacy));
}
console.log('PASS independent future-function source import, exact no-edit save and native formula exports');
