// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {DocumentSession} from '@office-ex/core';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {splitTextColumns,removeDuplicateRows,cleanDataText,consolidateData,flashFillData,goalSeek,simulateData} from '@office-ex/sheets';
const dir=process.argv[2],bytes=new Uint8Array(await readFile(join(dir,'external.xlsx'))),o=openSheetsXlsx(bytes,'m45-external'),s=new DocumentSession(o.document);
const a=(row,column,rowCount=1,columnCount=1,sheetId='sheet-1')=>({sheetId,range:{row,column,rowCount,columnCount}});
const c=(row,column,sheetId='sheet-1')=>({sheetId,row,column});
const run=plan=>s.execute(plan.command);
run(splitTextColumns(s.snapshot(),a(1,1,2),c(1,1),{kind:'delimiter',delimiter:',',quoted:true}));
run(removeDuplicateRows(s.snapshot(),a(4,1,4,2),[1],true));
run(cleanDataText(s.snapshot(),a(9,1),'trimClean'));
run(flashFillData(s.snapshot(),a(11,1,3),2));
run(consolidateData(s.snapshot(),[a(15,1,2,2),a(1,1,2,2,'sheet-2')],c(15,4),'sum',true,false));
run(goalSeek(s.snapshot(),c(19,3),c(19,1),30,0,20));
run(simulateData(s.snapshot(),c(19,3),[{cell:c(19,1),values:[2,4]},{cell:c(19,2),values:[3,5]}],c(21,1)));
const model=s.snapshot().document,edited=saveSheetsXlsx(bytes,model);
await writeFile(join(dir,'edited.xlsx'),edited);
const before=openOpc(bytes),after=openOpc(edited);
assert.deepEqual(after.parts.get('xl/worksheets/sheet2.xml'),before.parts.get('xl/worksheets/sheet2.xml'));
// The independent modern source contains theme/style metadata, so use a
// clean model with the same ordinary source cell values for BIFF8 output.
const legacy={...model,defaultTextStyle:{fontFamily:'Arial',fontSize:139700},sheets:model.sheets.map(sh=>({id:sh.id,name:sh.name,cells:Object.fromEntries(Object.entries(sh.cells).map(([k,v])=>[k,{value:v.value}])),rows:{},columns:{},merges:[]}))};
await writeFile(join(dir,'edited.xls'),writeLegacyXls(legacy));
