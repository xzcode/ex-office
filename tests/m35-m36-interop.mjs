// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
const root=process.argv[2],bytes=new Uint8Array(await readFile(join(root,'source.xlsx')));
const opened=openSheetsXlsx(bytes,'m35-m36-independent'),s=opened.document.sheets[0];
const expected={'1:1':'=TAKE(SEQUENCE(J1,2),-2)','1:4':'=MAP(A1#,LAMBDA(x,x*2))','1:7':'=REDUCE(0,D1#,LAMBDA(acc,item,acc+item))','4:1':'=SCAN(0,{1,2;3,4},LAMBDA(acc,item,acc+item))','4:4':'=MAKEARRAY(2,2,LAMBDA(rr,cc,rr*cc))'};
for(const [key,source]of Object.entries(expected))assert.equal(s.cells[key]?.value.source,source,key);
assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
s.cells['1:10']={value:{kind:'number',value:4}};
await writeFile(join(root,'edited.xlsx'),saveSheetsXlsx(bytes,opened.document));
