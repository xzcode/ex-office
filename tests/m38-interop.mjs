 // SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
const root=process.argv[2];
const bytes=new Uint8Array(await readFile(join(root,'names-source.xlsx')));
const opened=openSheetsXlsx(bytes,'m38-independent');
assert.equal(opened.document.definedNames?.length,4);
assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
const names=opened.document.definedNames;
assert.equal(names.find(n=>n.name==='Rate'&&n.sheetId)?.sheetId,'sheet-2');
assert.equal(names.find(n=>n.name==='DoubleIt')?.source,'=LAMBDA(x,x*2)');
opened.document.sheets[0].cells['1:1']={value:{kind:'number',value:20}};
const out=saveSheetsXlsx(bytes,opened.document);
await writeFile(join(root,'names-edited.xlsx'),out);
const edited=openSheetsXlsx(out,'m38-independent');
assert.equal(edited.document.definedNames.length,4);
assert.deepEqual(new Map(edited.cachedValues).get('sheet-1!1:2'),{kind:'number',value:70});

// An identity edit must update the imported optional named-range title vector.
edited.document.definedNames.find(n=>n.name==='Amounts').name='RenamedAmounts';
edited.document.sheets[0].cells['1:2'].value.source='=SUM(RenamedAmounts)';
const renamed=saveSheetsXlsx(out,edited.document);
await writeFile(join(root,'names-renamed.xlsx'),renamed);
assert.deepEqual(new Map(openSheetsXlsx(renamed,'m38-independent').cachedValues).get('sheet-1!1:2'),{kind:'number',value:70});
