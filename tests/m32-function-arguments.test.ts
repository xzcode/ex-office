// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {
 locateFormulaFunctionCall,createFunctionArgumentDraft,buildFunctionArguments,
 changeFunctionArgumentCount,functionArgumentFields,functionArgumentSchema,
 type FunctionArgumentDraft
} from '../packages/sheets/src/function-arguments.js';
import {availableFormulaFunctions} from '../packages/sheets/src/function-catalog.js';
import {parseFormula} from '../packages/sheets/src/formula.js';
import {message,availableLocales,validateCatalogs} from '@office-ex/i18n';
import {m32Catalogs} from '../packages/i18n/src/m32-catalogs.js';
const set=(draft:FunctionArgumentDraft,index:number,value:string):FunctionArgumentDraft=>({...draft,values:draft.values.map((old,i)=>i===index?value:old),supplied:draft.supplied.map((old,i)=>i===index?value.trim()!=='':old)});
const existing=(source:string,caret=source.indexOf('(')+1)=>createFunctionArgumentDraft(source,caret)!;

test('Argument wizard locates the caret function, selected outer call and incomplete calls',()=>{
 const source='=IF(A1>0,ROUND(SUM(B1:B2),2),99)+7';
 assert.equal(locateFormulaFunctionCall(source,source.indexOf('B1')+1)?.canonicalName,'SUM');
 assert.equal(locateFormulaFunctionCall(source,source.indexOf(',2')+1)?.canonicalName,'ROUND');
 assert.equal(locateFormulaFunctionCall(source,0,source.length)?.canonicalName,'IF');
 assert.equal(locateFormulaFunctionCall('=SUM(1,2)',9)?.canonicalName,'SUM');
 assert.equal(locateFormulaFunctionCall('=SUM(1,2',8)?.close,undefined);
 assert.equal(buildFunctionArguments(existing('=SUM(1,2')).source,'=SUM(1,2)');
 assert.equal(locateFormulaFunctionCall('=SUM(1)',NaN),undefined);
 assert.equal(locateFormulaFunctionCall('=SUM(1)',1,99),undefined);
 assert.equal(locateFormulaFunctionCall('text',1),undefined);
});
test('Argument splitting respects nested grouping, array delimiters and quoted text or sheet names',()=>{
 const source='=SUM((1+2),{1,2;3,4},IF(1,"a,b""c",0),\'O\'\'Brien, Q\'!A1)';
 const draft=existing(source);
 assert.deepEqual(draft.values,['(1+2)','{1,2;3,4}','IF(1,"a,b""c",0)',"'O''Brien, Q'!A1"]);
 assert.equal(buildFunctionArguments(draft).source,source);
 assert.deepEqual(buildFunctionArguments(draft).issues,[]);
});
test('Editing nested arguments preserves all surrounding source and does not mutate the original draft',()=>{
 const source='=1+ROUND(SUM(A1:A2),2)*7',draft=existing(source,source.indexOf('A1')+1),snapshot=JSON.stringify(draft);
 const result=buildFunctionArguments(set(draft,0,'A1:A3'));
 assert.equal(result.source,'=1+ROUND(SUM(A1:A3),2)*7');assert.equal(result.functionSource,'=SUM(A1:A3)');
 assert.equal(JSON.stringify(draft),snapshot);assert.deepEqual(result.issues,[]);
});
test('Creating a call replaces only its selected expression or completion token and preserves suffixes',()=>{
 const empty=createFunctionArgumentDraft('',0,0,'ROUND')!;
 assert.deepEqual(empty.values,['','']);
 assert.equal(buildFunctionArguments(set(set(empty,0,'1.475'),1,'2')).source,'=ROUND(1.475,2)');
 const partial=createFunctionArgumentDraft('=IF(1,RO,0)+7',8,8,'ROUND')!;
 assert.equal(buildFunctionArguments(set(set(partial,0,'2.5'),1,'0')).source,'=IF(1,ROUND(2.5,0),0)+7');
 const named=createFunctionArgumentDraft('=RO(1.25,1)+8',3,3,'ROUND')!;
 assert.equal(buildFunctionArguments(named).source,'=ROUND(1.25,1)+8');
 const selected=createFunctionArgumentDraft('=1+2*7',3,4,'ABS')!;
 assert.equal(buildFunctionArguments(set(selected,0,'-5')).source,'=1+ABS(-5)*7');
 assert.equal(createFunctionArgumentDraft('=1',NaN,NaN,'ABS'),undefined);
 assert.equal(createFunctionArgumentDraft('',0,0,'NOT_REGISTERED'),undefined);
});
test('Regional function names, decimal separators and future prefixes survive local edits',()=>{
 const options={mode:'regional' as const,locale:'de-DE'},source='=WENN(A1>0;SUMME(1,5;2);0)';
 const draft=createFunctionArgumentDraft(source,source.indexOf('1,5')+1,undefined,undefined,options)!;
 assert.equal(draft.call.canonicalName,'SUM');assert.deepEqual(draft.values,['1,5','2']);
 assert.equal(buildFunctionArguments(set(draft,1,'3,25'),options).source,'=WENN(A1>0;SUMME(1,5;3,25);0)');
 const created=createFunctionArgumentDraft('',0,0,'IF',options)!;
 assert.equal(buildFunctionArguments(set(set(created,0,'A1>0'),1,'1,5'),options).source,'=WENN(A1>0;1,5)');
 const future=existing('=_xlfn.XLOOKUP(2,A1:A3,B1:B3)');
 assert.equal(buildFunctionArguments(future).source,'=_xlfn.XLOOKUP(2,A1:A3,B1:B3)');
});
test('Required fields are guided without rewriting explicit omitted arguments or optional positions',()=>{
 let draft=createFunctionArgumentDraft('',0,0,'IF')!;
 assert.deepEqual(buildFunctionArguments(draft).issues,[{kind:'required',index:0},{kind:'required',index:1}]);
 draft=set(set(draft,0,'TRUE'),1,'1');assert.equal(buildFunctionArguments(draft).source,'=IF(TRUE,1)');
 for(const source of ['=IF(TRUE,,3)','=IF(TRUE,1,)','=ROUND(2,)']){
  const result=buildFunctionArguments(existing(source));assert.equal(result.source,source);assert.deepEqual(result.issues,[]);
 }
 assert.equal(buildFunctionArguments(set(existing('=IF(TRUE,1,3)'),1,'')).issues[0]?.kind,'required');
 const lookup=set(existing('=XLOOKUP(2,A1:A2,B1:B2)'),4,'0');
 assert.equal(buildFunctionArguments(lookup).source,'=XLOOKUP(2,A1:A2,B1:B2,,0)');
 assert.deepEqual(functionArgumentFields('TRUE',0),[]);
 assert.deepEqual(buildFunctionArguments(createFunctionArgumentDraft('',0,0,'TRUE')!).issues,[]);
});
test('Repeated criteria and condition groups require companions and never move their fixed prefix',()=>{
 for(const source of ['=COUNTIFS(A1:A3,">0")','=SUMIFS(B1:B3,A1:A3,">0")','=IFS(TRUE,1)']){
  const draft=existing(source),added=changeFunctionArgumentCount(draft,true),at=draft.values.length;
  assert.equal(buildFunctionArguments(added).source,source);
  const one=set(added,at,'C1:C3');assert.ok(buildFunctionArguments(one).issues.some(i=>i.kind==='required'&&i.index===at+1));
  const both=set(one,at+1,'2');assert.deepEqual(buildFunctionArguments(both).issues,[]);
  assert.equal(buildFunctionArguments(changeFunctionArgumentCount(both,false)).source,source);
 }
});
test('SWITCH and LET keep their final result fields after argument group changes',()=>{
 for(const source of ['=SWITCH(A1,1,10)','=SWITCH(A1,1,10,99)','=SWITCH(A1,1,10,2,20)','=SWITCH(A1,1,10,2,20,99)','=LET(total,1,total+2)','=LET(first,1,second,2,first+second)']){
  const draft=existing(source),added=changeFunctionArgumentCount(draft,true);
  assert.equal(buildFunctionArguments(draft).source,source);assert.deepEqual(buildFunctionArguments(draft).issues,[]);
  assert.equal(buildFunctionArguments(added).source,source);assert.equal(added.values.at(-1),draft.values.at(-1));
  assert.equal(buildFunctionArguments(changeFunctionArgumentCount(added,false)).source,source);
 }
 let draft=existing('=LET(total,1,total+2)');draft=changeFunctionArgumentCount(draft,true);draft=set(set(draft,2,'tax'),3,'0.1');
 assert.equal(buildFunctionArguments(draft).source,'=LET(total,1,tax,0.1,total+2)');
 assert.ok(buildFunctionArguments(existing('=LET(total,1)')).issues.some(i=>i.kind==='required'));
});
test('LAMBDA bindings remain distinct from the calculation and preserve invocation suffixes',()=>{
 const source='=LAMBDA(x,x+1)(5)',draft=existing(source),added=changeFunctionArgumentCount(draft,true);
 assert.deepEqual(draft.values,['x','x+1']);assert.equal(buildFunctionArguments(draft).source,source);
 assert.equal(buildFunctionArguments(added).source,source);
 assert.equal(buildFunctionArguments(set(added,1,'offset')).source,'=LAMBDA(x,offset,x+1)(5)');
 assert.equal(buildFunctionArguments(set(draft,0,'x.y')).issues[0]?.kind,'name');
 for(const name of ['A1','RC','R1C1','has space','1bad'])assert.equal(buildFunctionArguments(set(existing('=LET(total,1,total)'),0,name)).issues[0]?.kind,'name',name);
 assert.deepEqual(buildFunctionArguments(set(existing('=LET(total,1,total)'),0,'total.value')).issues,[]);
});
test('SORTBY permits omitted order arguments and SEQUENCE requires at least one actual value',()=>{
 for(const source of ['=SORTBY(A1:A3,B1:B3)','=SORTBY(A1:A3,B1:B3,,C1:C3)','=SORTBY(A1:A3,B1:B3,-1,C1:C3,1)']){
  const draft=existing(source);assert.equal(buildFunctionArguments(draft).source,source);assert.deepEqual(buildFunctionArguments(draft).issues,[]);
 }
 let sequence=createFunctionArgumentDraft('',0,0,'SEQUENCE')!;
 assert.ok(buildFunctionArguments(sequence).issues.some(i=>i.kind==='any-required'));
 assert.equal(functionArgumentFields('SEQUENCE',4)[0]?.required,false);
 assert.equal(functionArgumentFields('SEQUENCE',4)[0]?.defaultValue,'1');
 sequence=set(sequence,1,'3');assert.equal(buildFunctionArguments(sequence).source,'=SEQUENCE(,3)');assert.deepEqual(buildFunctionArguments(sequence).issues,[]);
 assert.ok(buildFunctionArguments(existing('=SEQUENCE(,)')).issues.some(i=>i.kind==='any-required'));
});
test('Syntax guidance preserves text literals and accepts error expressions for preview',()=>{
 const text=createFunctionArgumentDraft('',0,0,'LEN')!;
 assert.equal(buildFunctionArguments(set(text,0,'"a,b"')).source,'=LEN("a,b")');
 assert.ok(buildFunctionArguments(set(text,0,'"unfinished')).issues.some(i=>i.kind==='syntax'&&i.index===0));
 assert.deepEqual(buildFunctionArguments(set(text,0,'1/0')).issues,[]);
 assert.ok(buildFunctionArguments(existing('=ABS(1,2)')).issues.some(i=>i.kind==='arity'));
});
test('Each registered function has a usable argument schema and its example can be edited without source loss',()=>{
 for(const info of availableFormulaFunctions()){
  const draft=existing(info.example),result=buildFunctionArguments(draft);
  assert.ok(functionArgumentSchema(info.name),info.name);assert.equal(result.source,info.example,info.name);assert.deepEqual(result.issues,[],info.name);assert.doesNotThrow(()=>parseFormula(result.source),info.name);
 }
});
test('Argument wizard and spill messages cover all 22 candidate locales with matching placeholders',()=>{
 validateCatalogs();assert.equal(availableLocales().length,22);
 const baseline=Object.keys(m32Catalogs['en-US']).sort();
 for(const locale of availableLocales()){
  assert.deepEqual(Object.keys(m32Catalogs[locale]).sort(),baseline,locale);
  for(const key of baseline as (keyof typeof m32Catalogs['en-US'])[])assert.ok(message(locale,key,{name:'number1',address:'B2',range:'B2:C3',value:'1'}).trim(),locale+' '+key);
  assert.ok(message(locale,'formulaArgumentsRequiredError',{name:'number1'}).includes('number1'));
  assert.ok(message(locale,'formulaSpillReadOnly',{address:'B2'}).includes('B2'));
  assert.ok(message(locale,'formulaSpillRange',{range:'B2:C3'}).includes('B2:C3'));
 }
});
