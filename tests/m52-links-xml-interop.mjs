// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {WorkbookCalculator,BIFF8_FUNCTION_IDS} from '@office-ex/sheets';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const root=process.argv[2];
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx'))),o=openSheetsXlsx(bytes,'links-'+system),d=o.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 const calc=new WorkbookCalculator();
 assert.deepEqual(calc.calculate(d).get(s.id,1,3).hyperlink,{kind:'cell',sheetId:s.id,row:3,column:2});
 assert.equal(s.cells['5:3'],undefined);
 const next=structuredClone(d),ns=next.sheets[0];
 ns.cells['1:1']={value:{kind:'string',value:'#B9'}};
 ns.cells['2:1']={value:{kind:'string',value:'<root><v>changed</v><v>22</v></root>'}};
 assert.deepEqual(calc.calculate(next).get(s.id,1,3).hyperlink,{kind:'cell',sheetId:s.id,row:9,column:2});
 const edited=saveSheetsXlsx(bytes,next);
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 assert.deepEqual(openOpc(bytes).parts.get('xl/metadata.xml'),openOpc(edited).parts.get('xl/metadata.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}
const d=createDocument('sheets','legacy-links'),s=d.sheets[0];
s.cells['1:1']={value:{kind:'formula',source:'=HYPERLINK("#B9","Target")'}};
s.cells['2:1']={value:{kind:'formula',source:'=INFO("recalc")'}};
assert.equal(BIFF8_FUNCTION_IDS.HYPERLINK,359);assert.equal(BIFF8_FUNCTION_IDS.INFO,244);
await writeFile(join(root,'legacy.xls'),writeLegacyXls(d));
