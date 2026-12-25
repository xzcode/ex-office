// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {createDocument} from '@office-ex/core';
import {BIFF8_FUNCTION_IDS,formulaFromXlsx,availableFormulaFunctions} from '@office-ex/sheets';
import {M48_NAMES} from '../packages/sheets/src/m48-catalog.js';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const root=process.argv[2],cases=JSON.parse(await readFile(join(root,'cases.json'),'utf8'));
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx'))),o=openSheetsXlsx(bytes,'m48-external'),d=o.document,sh=d.sheets[0];
 assert.equal(d.dateSystem,system);
 for(const [i,[formula]]of cases.entries())assert.equal(sh.cells[(i+1)+':20']?.value.source,formulaFromXlsx(formula),formula);
 assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 // Source-only edit affects ROW/ISFORMULA metadata, numeric arrays and
 // cached results, without changing unrelated workbook parts.
 sh.cells['1:8']={value:{kind:'number',value:2}};
 sh.cells['1:1']={value:{kind:'number',value:6}};
 const edited=saveSheetsXlsx(bytes,d);await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
 const a=openOpc(bytes),b=openOpc(edited);assert.deepEqual(a.parts.get('xl/workbook.xml'),b.parts.get('xl/workbook.xml'));
}
const source=openSheetsXlsx(new Uint8Array(await readFile(join(root,'source-1900.xlsx'))),'m48-old').document;
const legacy=createDocument('sheets','m48-old'),sh=legacy.sheets[0];sh.name='Data';
for(const [key,c]of Object.entries(source.sheets[0].cells))if(c.value.kind!=='formula')sh.cells[key]={value:c.value};
const formulas=cases.filter(([f])=>Object.hasOwn(BIFF8_FUNCTION_IDS,f.slice(1).split('(')[0])&&!f.includes('{'));
for(const [i,[f]]of formulas.entries())sh.cells[(i+1)+':20']={value:{kind:'formula',source:f}};
await writeFile(join(root,'legacy.xls'),writeLegacyXls(legacy));
await writeFile(join(root,'legacy-cases.json'),JSON.stringify(formulas));
await writeFile(join(root,'ids.json'),JSON.stringify(Object.fromEntries(M48_NAMES.filter(n=>Object.hasOwn(BIFF8_FUNCTION_IDS,n)).map(n=>[n,BIFF8_FUNCTION_IDS[n]]))));
assert.equal(availableFormulaFunctions().length,367);
