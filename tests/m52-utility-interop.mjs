// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {BIFF8_FUNCTION_IDS} from '@office-ex/sheets';
const root=process.argv[2];
for(const system of ['1900','1904']){
 const path=join(root,'source-'+system+'.xlsx'),bytes=new Uint8Array(await readFile(path));
 const o=openSheetsXlsx(bytes,'utility-'+system),d=o.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 assert.equal(s.cells['4:5'].value.source,'=TEXTSPLIT("a,b;c,d",",",";")');
 assert.equal(s.cells['5:6'],undefined);
 s.cells['3:1']={value:{kind:'number',value:4}};
 s.cells['4:1']={value:{kind:'number',value:5}};
 s.cells['5:1']={value:{kind:'number',value:6}};
 const edited=saveSheetsXlsx(bytes,d);
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 assert.deepEqual(openOpc(bytes).parts.get('xl/metadata.xml'),openOpc(edited).parts.get('xl/metadata.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
const d=createDocument('sheets','legacy-utility'),s=d.sheets[0];
for(let i=1;i<=3;i++)s.cells[i+':1']={value:{kind:'number',value:i}};
s.rows['2']={hidden:true};
s.cells['1:2']={value:{kind:'formula',source:'=SUBTOTAL(109,A1:A3)'}};
s.cells['2:2']={value:{kind:'formula',source:'=DOLLAR(1234.567,2)'}};
assert.equal(BIFF8_FUNCTION_IDS.SUBTOTAL,344);assert.equal(BIFF8_FUNCTION_IDS.DOLLAR,13);
await writeFile(join(root,'legacy.xls'),writeLegacyXls(d));
