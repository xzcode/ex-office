// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,patchCommand,sheetPasswordHash,canEditProtectedCell,isHiddenFormula,type SheetsDocument} from '@office-ex/core';
import {setCellProtection,protectWorksheet,protectWorkbook,unprotect,setCells,pasteTsv,clearCells,formatCells,insertRows,renameSheet,deleteSheet,addSheet,moveSheet,exportTsv,WorkbookCalculator} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc,writeZip} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';
const fixture=()=>{const d=createDocument('sheets','m44');d.sheets[0]!.name='Sales';d.sheets[0]!.cells={'1:1':{value:{kind:'number',value:10}},'1:2':{value:{kind:'formula',source:'=A1*2'}},'1:3':{value:{kind:'number',value:30}}};return d;};
const range=(r:number,c:number,rowCount=1,columnCount=1)=>({row:r,column:c,rowCount,columnCount});
const book=(s:DocumentSession)=>s.snapshot().document as SheetsDocument;
function change(s:DocumentSession,r:number,c:number,value:number){return setCells(s.snapshot(),'sheet-1',[{row:r,column:c,cell:{...book(s).sheets[0]!.cells[r+':'+c],value:{kind:'number',value}}}]);}
function setup(s:DocumentSession){
 s.execute(setCellProtection(s.snapshot(),'sheet-1',range(1,1),false,false));
 s.execute(setCellProtection(s.snapshot(),'sheet-1',range(1,2),true,true));
 s.execute(protectWorksheet(s.snapshot(),'sheet-1','abc',[{name:'Input',range:range(2,1,2,2)}]));
}
test('M44 legacy password verifier, hidden and unlocked cells, explicit authorization',()=>{
 assert.equal(sheetPasswordHash('password'),'83AF');assert.equal(sheetPasswordHash('abc'),'CC1A');
 assert.throws(()=>sheetPasswordHash('密碼'),/ASCII/i);
 const s=new DocumentSession(fixture());setup(s);const sh=book(s).sheets[0]!;
 assert.equal(sh.protection?.passwordHash,'CC1A');assert.equal(canEditProtectedCell(sh,1,1),true);assert.equal(canEditProtectedCell(sh,1,2),false);assert.equal(canEditProtectedCell(sh,2,1),true);assert.equal(canEditProtectedCell(sh,4,1),false);assert.equal(isHiddenFormula(sh,1,2),true);
 const before=s.snapshot();assert.throws(()=>s.execute(unprotect(before,{kind:'sheet',sheetId:'sheet-1'},'wrong')),/incorrect/i);assert.deepEqual(s.snapshot(),before);
 assert.throws(()=>s.execute(patchCommand(before,'SHT-02',[{op:'delete',path:['sheets',0,'protection']}])) ,/password command/i);
 s.execute(unprotect(before,{kind:'sheet',sheetId:'sheet-1'},'abc'));assert.equal(book(s).sheets[0]!.protection,undefined);assert.equal(isHiddenFormula(book(s).sheets[0]!,1,2),false);
 s.undo();assert.ok(book(s).sheets[0]!.protection);s.redo();assert.equal(book(s).sheets[0]!.protection,undefined);
});
test('M44 session authority blocks whole-map, direct, batch, format and structural changes to protected cells',()=>{
 const s=new DocumentSession(fixture());setup(s);const before=s.snapshot();
 for(const cmd of [change(s,1,3,99),pasteTsv(before,'sheet-1',1,1,'11\t22'),formatCells(before,'sheet-1',range(1,1),{style:{bold:true}}),insertRows(before,'sheet-1',1),patchCommand(before,'SHT-02',[{op:'set',path:['sheets',0,'cells'],value:{}}])])
   assert.throws(()=>s.execute(cmd),/protected|locked|formatting/i);
 assert.deepEqual(s.snapshot(),before);
 s.execute(change(s,1,1,25));assert.equal(book(s).sheets[0]!.cells['1:1']!.value.kind,'number');
 s.execute(pasteTsv(s.snapshot(),'sheet-1',2,1,'5\t6\n7\t8'));assert.equal(book(s).sheets[0]!.cells['3:2']!.value.kind,'number');
 s.execute(clearCells(s.snapshot(),'sheet-1',range(1,1)));assert.deepEqual(book(s).sheets[0]!.cells['1:1'],{value:{kind:'blank'},protection:{locked:false}});
 s.undo();assert.deepEqual(book(s).sheets[0]!.cells['1:1']!.value,{kind:'number',value:25});
});
test('M44 workbook structure protection preserves edits and blocks add/delete/rename/reorder',()=>{
 const s=new DocumentSession(fixture());s.execute(addSheet(s.snapshot(),'Other','sheet-2'));s.execute(protectWorkbook(s.snapshot(),'abc'));
 const snap=s.snapshot();for(const c of [addSheet(snap,'Third','sheet-3'),renameSheet(snap,'sheet-1','Changed'),moveSheet(snap,'sheet-2',0),deleteSheet(snap,'sheet-2')])assert.throws(()=>s.execute(c),/structure is protected/i);
 s.execute(change(s,1,1,20));assert.equal(book(s).sheets[0]!.cells['1:1']!.value.kind,'number');
 assert.throws(()=>s.execute(unprotect(s.snapshot(),{kind:'workbook'},'wrong')),/incorrect/i);
 s.execute(unprotect(s.snapshot(),{kind:'workbook'},'abc'));s.execute(renameSheet(s.snapshot(),'sheet-1','Changed'));assert.equal(book(s).sheets[0]!.name,'Changed');
});
test('M44 hidden formulas are not copied as source; calculation still works',()=>{
 const s=new DocumentSession(fixture());setup(s);const d=book(s),c=new WorkbookCalculator().calculate(d);
 assert.equal(exportTsv(d,'sheet-1',range(1,2),{formulas:true,calculation:c}),'20');assert.equal(exportTsv(d,'sheet-1',range(1,2),{formulas:true}),'');
 assert.equal(c.get('sheet-1',1,2).value?.kind,'number');
});
test('M44 native workbook/worksheet/allowed ranges and cell protection roundtrip, style mapping and unprotect',()=>{
 const s=new DocumentSession(fixture());const plain=writeSheetsXlsx(book(s));setup(s);s.execute(protectWorkbook(s.snapshot(),'abc'));
 const bytes=saveSheetsXlsx(plain,book(s)),o=openSheetsXlsx(bytes,'m44'),d=o.document;
 assert.deepEqual(d.protection,book(s).protection);assert.deepEqual(d.sheets[0]!.protection,book(s).sheets[0]!.protection);
 assert.deepEqual(d.sheets[0]!.cells['1:1']!.protection,{locked:false});assert.deepEqual(d.sheets[0]!.cells['1:2']!.protection,{hidden:true});
 assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);assert.equal(o.native.conversionBlocked,true);assert.throws(()=>writeLegacyXls(d),/protection/i);
 const edit=new DocumentSession(d);edit.execute(change(edit,1,1,40));const edited=saveSheetsXlsx(bytes,book(edit)),reopen=openSheetsXlsx(edited,'m44');
 assert.deepEqual(reopen.document.sheets[0]!.cells['1:1']!.protection,{locked:false});assert.deepEqual(reopen.document.sheets[0]!.protection,d.sheets[0]!.protection);
 assert.deepEqual(openOpc(edited).parts.get('xl/styles.xml'),openOpc(bytes).parts.get('xl/styles.xml'));
 edit.execute(unprotect(edit.snapshot(),{kind:'sheet',sheetId:'sheet-1'},'abc'));edit.execute(unprotect(edit.snapshot(),{kind:'workbook'},'abc'));
 const final=openSheetsXlsx(saveSheetsXlsx(edited,book(edit)),'m44');assert.equal(final.document.protection,undefined);assert.equal(final.document.sheets[0]!.protection,undefined);assert.deepEqual(final.document.sheets[0]!.cells['1:2']!.protection,{hidden:true});
});
test('M44 unsupported modern password profiles and range password not silently bypassed',()=>{
 const s=new DocumentSession(fixture());setup(s);
 const bytes=writeSheetsXlsx(book(s)),parts=new Map(openOpc(bytes).parts),path='xl/worksheets/sheet1.xml',raw=new TextDecoder().decode(parts.get(path)!);
 for(const xml of [raw.replace(' password="CC1A"',' algorithmName="SHA-512" hashValue="AAAA" saltValue="AAAA" spinCount="100000"'),raw.replace('<protectedRange name=','<protectedRange password="CC1A" name=')]){
  const bad=new Map(parts);bad.set(path,new TextEncoder().encode(xml));assert.throws(()=>openSheetsXlsx(writeZip(bad),'m44'),/attribute/i);
 }
 validateCatalogs();
});
