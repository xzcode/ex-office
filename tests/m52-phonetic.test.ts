// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,validateCell,type CellValue,type SheetPhonetics} from '@office-ex/core';
import {WorkbookCalculator,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate,formulaToXlsx,formulaFromXlsx} from '@office-ex/sheets';
import {openSheetsXlsx,writeSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const s=(value:string)=>({kind:'string' as const,value});
const f=(source:string)=>({kind:'formula' as const,source});
const font={fontFamily:'Noto Sans JP',fontSize:76200,bold:false,italic:false,underline:false};
const annotation=(reading='トウキョウ'):SheetPhonetics=>({runs:[{start:0,end:2,text:reading}],font,type:'fullwidthKatakana',alignment:'center'});
const source=(reading='トウキョウ'):CellValue=>({...s('東京'),phonetic:annotation(reading)});
test('PHONETIC reads recorded pronunciation, top-left range, names, and leaves scalar references unannotated',()=>{
 const d=createDocument('sheets','phonetics'),sh=d.sheets[0]!;
 sh.cells['1:1']={value:source()};sh.cells['2:1']={value:s('大阪')};
 sh.cells['1:2']={value:f('=PHONETIC(A1:A2)')};sh.cells['2:2']={value:f('=A1')};
 sh.cells['3:2']={value:f('=LEN(A1)')};sh.cells['3:1']={value:{...s('東京駅ABC'),phonetic:annotation()}};
 sh.cells['4:2']={value:f('=PHONETIC(A3)')};
 d.definedNames=[{name:'City',source:'=Sheet1!$A$1'}];
 const c=new WorkbookCalculator(),r=c.calculate(d);
 assert.deepEqual(r.get(sh.id,1,2).value,s('トウキョウ'));
 assert.deepEqual(r.get(sh.id,2,2).value,s('東京'));
 assert.deepEqual(r.get(sh.id,1,1).value,s('東京'));
 assert.deepEqual(r.get(sh.id,3,2).value,{kind:'number',value:2});
 assert.deepEqual(r.get(sh.id,4,2).value,s('トウキョウ駅ABC'));
 assert.deepEqual(r.evaluate(sh.id,'=PHONETIC(City)').value,s('トウキョウ'));
 assert.deepEqual(r.evaluate(sh.id,'=PHONETIC(INDIRECT("A1"))').value,s('トウキョウ'));
 assert.deepEqual(r.evaluate(sh.id,'=PHONETIC("ABC")').value,s('ABC'));
 assert.deepEqual(r.evaluate(sh.id,'=PHONETIC(A2)').value,s('大阪'));
 assert.equal(formulaFromXlsx(formulaToXlsx('=PHONETIC(A1)')),'=PHONETIC(A1)');
 const next=structuredClone(d);next.sheets[0]!.cells['1:1']={value:source('とうきょう')};
 assert.deepEqual(c.calculate(next).get(sh.id,1,2).value,s('とうきょう'));
 const prev=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,1)));
 const delta=unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(prev,next,2));assert.equal(delta.kind,'delta');
 const worker=new WorkbookCalculator();assert.deepEqual(worker.calculate(prev.document).get(sh.id,1,2).value,s('トウキョウ'));
 const updated=applyCalculationUpdate(prev,delta);assert.deepEqual(worker.calculate(updated.document).get(sh.id,1,2).value,s('とうきょう'));
 const overwritten=structuredClone(next);overwritten.sheets[0]!.cells['1:1']={value:s('東京')};
 assert.deepEqual(c.calculate(overwritten).get(sh.id,1,2).value,s('東京'));
});
test('source annotation validates disjoint in-bounds Unicode ranges and permitted metadata',()=>{
 validateCell({value:source()});
 for(const phonetic of [
   {...annotation(),runs:[{start:0,end:3,text:'x'}]},
   {...annotation(),runs:[{start:0,end:2,text:'x'},{start:1,end:2,text:'y'}]},
   {...annotation(),type:'invalid'},
   {...annotation(),runs:[{start:0,end:1,text:''}]},
 ])assert.throws(()=>validateCell({value:{...s('東京'),phonetic}}));
 assert.throws(()=>validateCell({value:{...s('🙂'),phonetic:{...annotation(),runs:[{start:0,end:1,text:'x'}]}}}));
 assert.throws(()=>validateCell({value:{kind:'number',value:1,phonetic:annotation()}}));
});
test('native XLSX preserves recorded readings and font identity on edits and copies; legacy loss blocked',()=>{
 const d=createDocument('sheets','phonetic-native'),sh=d.sheets[0]!;
 sh.cells['1:1']={value:source(),richText:[{text:'東',style:{bold:true}},{text:'京'}]};
 sh.cells['1:2']={value:f('=PHONETIC(A1)')};
 const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId),cell=opened.document.sheets[0]!.cells['1:1']!;
 assert.deepEqual(cell.value,source());assert.deepEqual(cell.richText,sh.cells['1:1']!.richText);
 assert.deepEqual(new Map(opened.cachedValues).get(sh.id+'!1:2'),s('トウキョウ'));
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 const next=structuredClone(opened.document),ns=next.sheets[0]!;
 ns.cells['2:1']={value:{...s('大阪'),phonetic:{...annotation('オオサカ'),font:{...font,fontFamily:'Different Japanese Font',fontSize:88900}}}};
 ns.cells['2:2']={value:f('=PHONETIC(A2)')};
 ns.cells['3:1']=structuredClone(ns.cells['1:1']!);ns.cells['3:2']={value:f('=PHONETIC(A3)')};
 const edited=saveSheetsXlsx(bytes,next),reopened=openSheetsXlsx(edited,d.documentId);
 for(const key of ['1:1','2:1','3:1'])assert.deepEqual(reopened.document.sheets[0]!.cells[key],ns.cells[key]);
 assert.deepEqual(new Map(reopened.cachedValues).get(sh.id+'!2:2'),s('オオサカ'));
 assert.deepEqual(new Map(reopened.cachedValues).get(sh.id+'!3:2'),s('トウキョウ'));
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(edited).parts.get('xl/workbook.xml'));
 assert.throws(()=>writeLegacyXls(next),{code:'unsupported'});
});

