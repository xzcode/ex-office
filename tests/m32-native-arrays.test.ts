// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument} from '@office-ex/core';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc,writeZip} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const n=(value:number)=>({value:{kind:'number' as const,value}});
const f=(source:string)=>({value:{kind:'formula' as const,source}});
const text=(bytes:Uint8Array,path='xl/worksheets/sheet1.xml')=>new TextDecoder().decode(openOpc(bytes).parts.get(path));
const cache=(bytes:Uint8Array)=>new Map(openSheetsXlsx(bytes,'arrays').cachedValues);
function change(bytes:Uint8Array,path:string,edit:(source:string)=>string){const parts=new Map(openOpc(bytes).parts);parts.set(path,new TextEncoder().encode(edit(new TextDecoder().decode(parts.get(path)))));return writeZip(Object.fromEntries(parts));}
test('Dynamic XLSX writes native XLDAPR metadata, array bounds and typed scalar caches without mutating source',()=>{
 const d=createDocument('sheets','arrays'),s=d.sheets[0]!;s.cells['1:1']=f('=SEQUENCE(2,3)');s.cells['4:1']=f('={"hi",TRUE,#N/A}');
 const before=JSON.stringify(d),bytes=writeSheetsXlsx(d),xml=text(bytes);assert.equal(JSON.stringify(d),before);
 assert.match(xml,/<c r="A1" cm="1"><f t="array" ref="A1:C2">/);assert.match(text(bytes,'xl/metadata.xml'),/XLDAPR/);
 const reopened=openSheetsXlsx(bytes,d.documentId),values=new Map(reopened.cachedValues);
 assert.deepEqual(values.get('sheet-1!2:3'),{kind:'number',value:6});assert.deepEqual(values.get('sheet-1!4:2'),{kind:'boolean',value:true});assert.deepEqual(values.get('sheet-1!4:3'),{kind:'error',value:'#N/A'});
 assert.deepEqual(Object.keys(reopened.document.sheets[0]!.cells).sort(),['1:1','4:1']);
 assert.deepEqual(saveSheetsXlsx(bytes,reopened.document),bytes,'No-edit save preserves the exact package');
});
test('Edited dynamic source grows and shrinks caches while retaining independently formatted child cells',()=>{
 const d=createDocument('sheets','arrays'),s=d.sheets[0]!;s.cells['1:10']=n(3);s.cells['1:1']=f('=SEQUENCE(J1,2)');s.cells['2:2']={value:{kind:'blank'},style:{bold:true}};
 const bytes=writeSheetsXlsx(d),source=openSheetsXlsx(bytes,d.documentId);const child=source.document.sheets[0]!.cells['2:2'];assert.equal(child?.value.kind,'blank');assert.equal(child?.style?.bold,true);
 source.document.sheets[0]!.cells['1:10']=n(2);const shrunk=saveSheetsXlsx(bytes,source.document);assert.match(text(shrunk),/ref="A1:B2"/);assert.ok(!cache(shrunk).has('sheet-1!3:2'));assert.doesNotMatch(text(shrunk),/<c r="B3"/);
 const next=openSheetsXlsx(shrunk,d.documentId);next.document.sheets[0]!.cells['1:10']=n(4);const grown=saveSheetsXlsx(shrunk,next.document);assert.match(text(grown),/ref="A1:B4"/);assert.deepEqual(cache(grown).get('sheet-1!4:2'),{kind:'number',value:8});
 const last=openSheetsXlsx(grown,d.documentId);delete last.document.sheets[0]!.cells['1:1'];const removed=saveSheetsXlsx(grown,last.document);assert.doesNotMatch(text(removed),/t="array"/);assert.deepEqual(openSheetsXlsx(removed,d.documentId).document.sheets[0]!.cells['2:2'],child);
});
test('Blocked and empty arrays preserve modern typed errors and recover after the blocker is removed',()=>{
 const d=createDocument('sheets','arrays'),s=d.sheets[0]!;s.cells['1:1']=f('=SEQUENCE(2,2)');s.cells['2:2']=n(999);s.cells['1:5']=f('=FILTER({1;2},{FALSE;FALSE})');
 const bytes=writeSheetsXlsx(d);assert.deepEqual(cache(bytes).get('sheet-1!1:1'),{kind:'error',value:'#SPILL!'});assert.deepEqual(cache(bytes).get('sheet-1!1:5'),{kind:'error',value:'#CALC!'});assert.match(text(bytes),/ref="A1"/);
 const source=openSheetsXlsx(bytes,d.documentId);assert.deepEqual(source.document.sheets[0]!.cells['2:2'],n(999));delete source.document.sheets[0]!.cells['2:2'];const fixed=saveSheetsXlsx(bytes,source.document);assert.match(text(fixed),/ref="A1:B2"/);assert.deepEqual(cache(fixed).get('sheet-1!2:2'),{kind:'number',value:4});
});
test('Adding arrays to a source workbook installs a native metadata part and relationship atomically',()=>{
 const d=createDocument('sheets','arrays');d.sheets[0]!.cells['1:1']=n(7);const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId);opened.document.sheets[0]!.cells['1:4']=f('=SEQUENCE(2)');
 const edited=saveSheetsXlsx(bytes,opened.document),after=openSheetsXlsx(edited,d.documentId);assert.ok(after.native.dynamicMetadataPath);assert.deepEqual(new Map(after.cachedValues).get('sheet-1!2:4'),{kind:'number',value:2});assert.equal(after.native.dynamicArrays.get('sheet-1')?.get('1:4')?.rowCount,2);
});
test('Unknown metadata, legacy CSE arrays, missing indices and overlapping caches remain protected',()=>{
 const d=createDocument('sheets','arrays');d.sheets[0]!.cells['1:1']=f('=SEQUENCE(2,2)');const bytes=writeSheetsXlsx(d);
 for(const broken of [change(bytes,'xl/metadata.xml',s=>s.replace('XLDAPR','UNKNOWN')),change(bytes,'xl/metadata.xml',s=>s.replace('fCollapsed="0"','fCollapsed="1"')),change(bytes,'xl/worksheets/sheet1.xml',s=>s.replace('cm="1"','cm="2"')),change(bytes,'xl/worksheets/sheet1.xml',s=>s.replace(' cm="1"','')),change(bytes,'xl/worksheets/sheet1.xml',s=>s.replace('<c r="B2"><v>4</v></c>','<c r="B2"><f>1+2</f><v>3</v></c>')),change(bytes,'xl/worksheets/sheet1.xml',s=>s.replace('</sheetData>','</sheetData><mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>'))])assert.throws(()=>openSheetsXlsx(broken,d.documentId),{code:'unsupported'});
});
test('Legacy XLS never writes modern array tokens or unassigned BIFF error codes',()=>{
 const d=createDocument('sheets','arrays');for(const source of ['=SEQUENCE(2)','=TRANSPOSE({1,2})','=LET(x,2,x+1)']){d.sheets[0]!.cells['1:1']=f(source);assert.throws(()=>writeLegacyXls(d),{code:'unsupported'});}
 for(const error of ['#SPILL!','#CALC!'] as const){d.sheets[0]!.cells['1:1']={value:{kind:'error',value:error}};assert.throws(()=>writeLegacyXls(d),{code:'unsupported'});}
});
