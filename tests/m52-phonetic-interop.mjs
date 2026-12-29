// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {WorkbookCalculator} from '@office-ex/sheets';
const root=process.argv[2];
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx')));
 const opened=openSheetsXlsx(bytes,'phonetic-'+system),d=opened.document,s=d.sheets[0];
 assert.equal(d.dateSystem,system);assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 assert.equal(s.cells['1:1'].value.value,'東京');assert.equal(s.cells['1:1'].value.phonetic.runs[0].text,'トウキョウ');
 assert.equal(s.cells['2:1'].value.phonetic.runs[0].text,'オオサカ');
 assert.equal(s.cells['1:1'].value.phonetic.font.fontFamily,'Noto Sans JP');
 const calc=new WorkbookCalculator();
 assert.equal(calc.calculate(d).get(s.id,1,3).value.value,'トウキョウ');
 assert.equal(calc.calculate(d).get(s.id,2,3).value.value,'オオサカ');
 const next=structuredClone(d),ns=next.sheets[0];
 ns.cells['1:1'].value.phonetic.runs[0].text='とうきょう';
 ns.cells['1:1'].value.phonetic.type='Hiragana';
 ns.cells['1:1'].value.phonetic.font.fontFamily='Noto Serif JP';
 ns.cells['1:1'].value.phonetic.font.fontSize=88900;
 ns.cells['3:1']=structuredClone(ns.cells['2:1']);
 ns.cells['3:3']={value:{kind:'formula',source:'=PHONETIC(A3)'}};
 assert.equal(calc.calculate(next).get(s.id,1,3).value.value,'とうきょう');
 const edited=saveSheetsXlsx(bytes,next),r=openSheetsXlsx(edited,'phonetic-'+system);
 assert.equal(r.document.sheets[0].cells['1:1'].value.phonetic.font.fontFamily,'Noto Serif JP');
 assert.deepEqual(r.document.sheets[0].cells['3:1'].value,ns.cells['3:1'].value);
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),edited);
}

