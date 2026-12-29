// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {SUPPORTED_FUNCTIONS} from '@office-ex/sheets';
import {FORMULA_FUNCTION_CATALOG,availableFormulaFunctions} from '../packages/sheets/src/function-catalog.js';
import {getFormulaAssistance,completeFormulaFunction,insertFormulaFunction,cycleFormulaReferences} from '../packages/sheets/src/formula-assistance.js';
import {message,availableLocales,validateCatalogs} from '@office-ex/i18n';
const marked=(text:string)=>{const caret=text.indexOf('|');return {source:text.replace('|',''),caret};};
test('Every implemented formula has explicit discoverable syntax, example and partial scope',()=>{
 const names=FORMULA_FUNCTION_CATALOG.map(f=>f.name);assert.equal(new Set(names).size,names.length);
 assert.deepEqual(availableFormulaFunctions().map(f=>f.name).sort(),[...SUPPORTED_FUNCTIONS].sort());
 for(const f of availableFormulaFunctions()){assert.ok(f.example.startsWith('='+f.name+'('),f.name);assert.ok(['scalar-range','lookup-linear','lookup-search','date-serial','dynamic-array','lexical','local-data'].includes(f.scope));assert.equal(f.scope==='local-data',f.name.startsWith('CUBE')||f.name==='RTD',f.name);}
});
test('Function completion operates at the caret and retains the remainder of nested expressions',()=>{
 const {source,caret}=marked('=IF(A1>0,SU|,0)'),result=getFormulaAssistance(source,caret);
 assert.equal(result.call?.info.name,'IF');assert.equal(result.call?.argument,1);
 assert.ok(result.completion?.items.some(i=>i.name==='SUM'));
 const edit=completeFormulaFunction(source,caret,'SUM')!;assert.equal(edit.source,'=IF(A1>0,SUM(,0)');assert.equal(edit.source.slice(edit.selectionStart),',0)');
 const middle=marked('=SU|M(A1:B2)+5'),reused=completeFormulaFunction(middle.source,middle.caret,'SUM')!;assert.equal(reused.source,'=SUM(A1:B2)+5');assert.equal(reused.selectionStart,5);
});
test('Strings, sheet names, references and invalid draft positions never offer unrelated completions',()=>{
 for(const text of ['="SU|"','=IF(A1="SU|",1,2)',"='SU|M'!A1",'="abc""SU|"','="SU|',"=SUM!SU|",'=SUM(A1:SU|','=A1SU|']){
  const {source,caret}=marked(text);assert.equal(getFormulaAssistance(source,caret).completion,undefined,text);
 }
 assert.deepEqual(getFormulaAssistance('=SUM(',NaN),{});assert.deepEqual(getFormulaAssistance('='+ 'A'.repeat(8200),10),{});
 assert.equal(completeFormulaFunction('=SU',3,'UNKNOWN'),undefined);
});
test('Parameter help follows nested calls, grouping and the selected regional separator',()=>{
 const nested=marked('=IF(A1>0,SUM(A1,B1),ROUND(B1,|2))');
 assert.equal(getFormulaAssistance(nested.source,nested.caret).call?.info.name,'ROUND');assert.equal(getFormulaAssistance(nested.source,nested.caret).call?.argument,1);
 const grouping=marked('=SUM((A1+B1),|2)');assert.equal(getFormulaAssistance(grouping.source,grouping.caret).call?.argument,1);
 const quoted=marked('=IF(A1="a,b",|2,3)');assert.equal(getFormulaAssistance(quoted.source,quoted.caret).call?.argument,1);
 const german=marked('=WENN(A1>0;SUM|;0)'),options={mode:'regional' as const,locale:'de-DE'};
 assert.equal(getFormulaAssistance(german.source,german.caret,options).call?.info.name,'IF');assert.equal(getFormulaAssistance(german.source,german.caret,options).call?.argument,1);
 assert.equal(completeFormulaFunction(german.source,german.caret,'SUMME',options)?.source,'=WENN(A1>0;SUMME(;0)');
 const future=marked('=_xlfn.XLOOKUP(A1,B1:B3,|C1:C3)');assert.equal(getFormulaAssistance(future.source,future.caret).call?.info.name,'XLOOKUP');
 const unknown=marked('=IF(A1,NOSUCH(|),0)');assert.equal(getFormulaAssistance(unknown.source,unknown.caret).unknownFunction,'NOSUCH');assert.equal(getFormulaAssistance(unknown.source,unknown.caret).call,undefined);
});
test('Function insertion preserves selected suffix and canonical or localized identity',()=>{
 assert.deepEqual(insertFormulaFunction('',0,0,'SUM'),{source:'=SUM()',selectionStart:5,selectionEnd:5});
 assert.deepEqual(insertFormulaFunction('=1+2',1,2,'ABS'),{source:'=ABS()+2',selectionStart:5,selectionEnd:5});
 assert.equal(insertFormulaFunction('=1+',3,3,'AVERAGE',{mode:'regional',locale:'de-DE'})?.source,'=1+MITTELWERT()');
 assert.equal(insertFormulaFunction('',0,0,'NOT_IMPLEMENTED'),undefined);
});
test('F4 cycles relative, absolute, row-absolute and column-absolute references without rewriting strings',()=>{
 let source='=A1',caret=3;
 for(const expected of ['=$A$1','=A$1','=$A1','=A1']){const edit=cycleFormulaReferences(source,caret)!;assert.equal(edit.source,expected);source=edit.source;caret=edit.selectionEnd;}
 const text='=SUM(A1:B$2)+"A1"';const edit=cycleFormulaReferences(text,5,11)!;assert.equal(edit.source,'=SUM($A$1:$B2)+"A1"');
 const literal=marked('=SUM("A|1",B1)');assert.equal(cycleFormulaReferences(literal.source,literal.caret),undefined);
 const sheet=marked("='A1'!B|2+ABC1!C3");assert.equal(cycleFormulaReferences(sheet.source,sheet.caret)?.source,"='A1'!$B$2+ABC1!C3");
 const name=marked('=ABC|1!C3');assert.equal(cycleFormulaReferences(name.source,name.caret),undefined);
 assert.equal(cycleFormulaReferences('=XFE1',5),undefined);assert.equal(cycleFormulaReferences('=A1048577',9),undefined);
});
test('Formula assistant UI keys exist in every candidate locale and retain argument placeholders',()=>{
 validateCatalogs();assert.equal(availableLocales().length,22);
 for(const locale of availableLocales()){
  assert.ok(message(locale,'formulaInsertFunction').length>0);
  const current=message(locale,'formulaParameterCurrent',{index:2,name:'criteria'});assert.ok(current.includes('2')&&current.includes('criteria'));
  assert.ok(message(locale,'formulaUnsupported',{name:'NOSUCH'}).includes('NOSUCH'));
 }
});
