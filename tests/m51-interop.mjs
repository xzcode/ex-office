// SPDX-License-Identifier: MIT
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import assert from 'node:assert/strict';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {createDocument} from '@office-ex/core';
import {cellFromInput,regionalCurrencyFormat} from '@office-ex/sheets';
const root=process.argv[2];
for(const system of ['1900','1904']){
 const path=join(root,'source-'+system+'.xlsx'),bytes=new Uint8Array(await readFile(path));
 const opened=openSheetsXlsx(bytes,'m51-'+system),d=opened.document,s=d.sheets[0],opts={mode:'regional',locale:'de-DE',dateSystem:system};
 assert.equal(d.dateSystem,system);assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 s.cells['1:1']=cellFromInput('1.234,50 EUR',opts,{...s.cells['1:1'],numberFormat:regionalCurrencyFormat('de-DE').format});
 s.cells['1:2']=cellFromInput('27.11.2024',opts,s.cells['1:2']);
 s.cells['1:3']=cellFromInput('=SUMME(A1;1,5)',opts,s.cells['1:3']);
 const edited=saveSheetsXlsx(bytes,d);
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
 // Independent legacy fixture: imported XLSX print metadata must not be stripped to force conversion.
 const old=createDocument('sheets','m51-legacy-'+system);old.dateSystem=system;
 const target=old.sheets[0];for(const k of ['1:1','1:2','1:3']){const c=s.cells[k];target.cells[k]={value:c.value,...(c.numberFormat?{numberFormat:c.numberFormat}:{})};}
 await writeFile(join(root,'edited-'+system+'.xls'),writeLegacyXls(old));
}
