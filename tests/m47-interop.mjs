// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {availableFormulaFunctions,BIFF8_FUNCTION_IDS,formulaFromXlsx,WorkbookCalculator} from '@office-ex/sheets';
import {M47_NAMES} from '../packages/sheets/src/m47-catalog.js';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const root=process.argv[2],cases=JSON.parse(await readFile(join(root,'cases.json'),'utf8'));
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx')));
 const opened=openSheetsXlsx(bytes,'m47-independent'),d=opened.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);
 for(const [i,[formula]]of cases.entries())assert.equal(s.cells[(i+1)+':20']?.value.source,formulaFromXlsx(formula),formula);
 assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 s.cells['2:3']={value:{kind:'number',value:15}};
 const edited=saveSheetsXlsx(bytes,d);
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
 const reopened=openSheetsXlsx(edited,d.documentId);assert.equal(reopened.document.sheets[0].cells['2:3'].value.value,15);
 const orig=openOpc(bytes),next=openOpc(edited);assert.deepEqual(next.parts.get('xl/workbook.xml'),orig.parts.get('xl/workbook.xml'));
}
const plain=openSheetsXlsx(new Uint8Array(await readFile(join(root,'source-1900.xlsx'))),'m47-legacy').document,legacy=createDocument('sheets','m47-legacy');
const sh=legacy.sheets[0];sh.name='Data';
for(const [key,cell]of Object.entries(plain.sheets[0].cells)){if(cell.value.kind!=='formula')sh.cells[key]={value:cell.value};}
const formulas=cases.filter(([f])=>Object.hasOwn(BIFF8_FUNCTION_IDS,f.slice(1).split('(')[0])&&!f.includes('{'));
for(const [i,[f]]of formulas.entries())sh.cells[(i+1)+':20']={value:{kind:'formula',source:f}};
await writeFile(join(root,'legacy.xls'),writeLegacyXls(legacy));
await writeFile(join(root,'legacy-formulas.json'),JSON.stringify(formulas));
await writeFile(join(root,'biff8-ids.json'),JSON.stringify(Object.fromEntries(M47_NAMES.filter(n=>Object.hasOwn(BIFF8_FUNCTION_IDS,n)).map(n=>[n,BIFF8_FUNCTION_IDS[n]]))));
assert.equal(availableFormulaFunctions().length,278);
