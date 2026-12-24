// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetsDocument,type ConditionalRuleInput,type SheetConditionalRule,type Color} from '@office-ex/core';
import {WorkbookCalculator,projectConditionalFormatting,addConditionalRule,replaceConditionalRule,moveConditionalRule,removeConditionalRule,insertRows,renameSheet,changeDefinedName,setCells,calculationKey} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';
const color=(red:number,green:number,blue:number):Color=>({kind:'rgba',red,green,blue,alpha:255}),red=color(255,0,0),green=color(0,255,0),blue=color(0,0,255),yellow=color(255,255,0);
const range=(row:number,column:number,rowCount=1,columnCount=1)=>({row,column,rowCount,columnCount});
const numeric=(value:number)=>({value:{kind:'number' as const,value}});
const fixture=()=>{const d=createDocument('sheets','m41');d.sheets[0]!.name='Data';[0,25,50,75,100].forEach((n,i)=>d.sheets[0]!.cells[(i+1)+':1']=numeric(n));return d;};
const stops=[{type:'min' as const},{type:'max' as const}];
const render=(d:SheetsDocument)=>projectConditionalFormatting(d,d.sheets.filter(s=>s.conditionalRules?.length).map(s=>({sheetId:s.id,rules:s.conditionalRules!})),new WorkbookCalculator().calculate(d));
const at=(d:SheetsDocument,row:number,column=1)=>render(d).cells.get(calculationKey('sheet-1',row,column));
function rules(d:SheetsDocument,items:ConditionalRuleInput[]){d.sheets[0]!.conditionalRules=items.map((r,i)=>({...r,priority:i+1}));return d;}
test('M41 color scales interpolate 2/3 colors, percent and percentile thresholds',()=>{
 const d=rules(fixture(),[{type:'colorScale',ranges:[range(1,1,5)],thresholds:stops,colors:[red,green]}]);
 assert.deepEqual(at(d,1)?.fill,red);assert.deepEqual(at(d,3)?.fill,color(128,128,0));assert.deepEqual(at(d,5)?.fill,green);
 d.sheets[0]!.conditionalRules=[{type:'colorScale',priority:1,ranges:[range(1,1,5)],thresholds:[{type:'min'},{type:'percentile',value:50},{type:'max'}],colors:[red,yellow,green]}];
 assert.deepEqual(at(d,3)?.fill,yellow);assert.deepEqual(at(d,4)?.fill,color(128,255,0));
});
test('M41 data bars and 3/4/5 icons respect threshold, strict, reverse, lengths and hide value',()=>{
 const d=rules(fixture(),[{type:'dataBar',ranges:[range(1,1,5)],thresholds:stops,color:blue,minLength:10,maxLength:90,showValue:false},{type:'iconSet',ranges:[range(1,1,5)],thresholds:[{type:'num',value:0},{type:'num',value:25,inclusive:false},{type:'num',value:75}],iconSet:'3Arrows',reverse:true,showValue:true}]);
 assert.equal(at(d,1)?.bar?.fraction,.1);assert.equal(at(d,3)?.bar?.fraction,.5);assert.equal(at(d,5)?.bar?.fraction,.9);
 assert.equal(at(d,2)?.icon?.index,2);assert.equal(at(d,3)?.icon?.index,1);assert.equal(at(d,4)?.icon?.index,0);assert.equal(at(d,3)?.hideValue,true);
 for(const set of ['4Rating','5Arrows'] as const){const count=Number(set[0]);rules(d,[{type:'iconSet',ranges:[range(1,1,5)],thresholds:Array.from({length:count},(_,i)=>({type:'percent' as const,value:i*100/count})),iconSet:set,reverse:false,showValue:true}]);assert.equal(at(d,5)?.icon?.index,count-1);}
});
test('M41 duplicates and unique distinguish types and ignore blanks/errors; rank includes ties',()=>{
 const d=fixture(),s=d.sheets[0]!;
 s.cells['1:2']={value:{kind:'string',value:'Alpha'}};s.cells['2:2']={value:{kind:'string',value:'ALPHA'}};s.cells['3:2']=numeric(1);s.cells['4:2']={value:{kind:'string',value:'1'}};
 rules(d,[{type:'duplicateValues',ranges:[range(1,2,6)],style:{fill:red}},{type:'uniqueValues',ranges:[range(1,2,6)],style:{fill:green}},{type:'top10',ranges:[range(1,1,5)],rank:40,percent:true,bottom:false,style:{bold:true}}]);
 assert.deepEqual(at(d,1,2)?.fill,red);assert.deepEqual(at(d,2,2)?.fill,red);assert.deepEqual(at(d,3,2)?.fill,green);assert.deepEqual(at(d,4,2)?.fill,green);assert.equal(at(d,5,2),undefined);
 assert.equal(at(d,3),undefined);assert.equal(at(d,4)?.bold,true);assert.equal(at(d,5)?.bold,true);
 s.cells['3:1']=numeric(75);assert.equal(at(d,3)?.bold,true);
});
test('M41 actual relative formulas color empty cells, respect names and stop/priority',()=>{
 const d=fixture();d.definedNames=[{name:'Cutoff',source:'=50'}];
 rules(d,[{type:'expression',ranges:[range(1,2,5)],formula:'=$A1>=Cutoff',style:{fill:red},stopIfTrue:true},{type:'expression',ranges:[range(1,2,5)],formula:'=TRUE',style:{fill:green,bold:true}}]);
 const before=structuredClone(d);assert.deepEqual(at(d,1,2),{fill:green,bold:true});assert.deepEqual(at(d,3,2),{fill:red});assert.deepEqual(d,before);
 const c=new DocumentSession(d);c.execute(moveConditionalRule(c.snapshot(),'sheet-1',2,-1));
 const next=c.snapshot().document as SheetsDocument;assert.deepEqual(at(next,3,2),{fill:green,bold:true});c.undo();assert.deepEqual(c.snapshot().document,d);
});
test('M41 aggregate projections suppress stale unknowns and include spill cells',()=>{
 const d=rules(fixture(),[{type:'colorScale',ranges:[range(1,1,6)],thresholds:stops,colors:[red,green]}]);d.sheets[0]!.cells['6:1']={value:{kind:'formula',source:'=UNKNOWNFUNC(1)'}};
 const p=render(d);assert.equal(p.incomplete,true);assert.equal(p.cells.size,0);
 delete d.sheets[0]!.cells['6:1'];d.sheets[0]!.cells['1:3']={value:{kind:'formula',source:'=SEQUENCE(3)' }};
 rules(d,[{type:'colorScale',ranges:[range(1,3,3)],thresholds:stops,colors:[red,green]}]);
 assert.deepEqual(at(d,1,3)?.fill,red);assert.deepEqual(at(d,3,3)?.fill,green);
});
test('M41 native advanced rule roundtrip, metadata preserving cell edit and rule edit',()=>{
 const d=rules(fixture(),[
  {type:'colorScale',ranges:[range(1,1,5)],thresholds:stops,colors:[red,green]},
  {type:'dataBar',ranges:[range(1,1,5)],thresholds:stops,color:blue,minLength:10,maxLength:90,showValue:false},
  {type:'iconSet',ranges:[range(1,1,5)],thresholds:[{type:'percent',value:0},{type:'percent',value:33},{type:'percent',value:67,inclusive:false}],iconSet:'3TrafficLights1',reverse:true,showValue:true},
  {type:'duplicateValues',ranges:[range(1,1,5)],style:{fill:red}},
  {type:'uniqueValues',ranges:[range(1,1,5)],style:{color:blue}},
  {type:'top10',ranges:[range(1,1,5)],rank:10,percent:true,bottom:true,style:{bold:true}},
  {type:'expression',ranges:[range(1,2,5)],formula:'=$A1>=50',style:{fill:yellow},stopIfTrue:true},
 ]);
 const bytes=writeSheetsXlsx(d),opened=openSheetsXlsx(bytes,d.documentId);
 assert.deepEqual(opened.document.sheets[0]!.conditionalRules,d.sheets[0]!.conditionalRules);
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 const xml=new TextDecoder().decode(openOpc(bytes).parts.get('xl/worksheets/sheet1.xml')!);
 assert.match(xml,/type="dataBar"/);assert.match(xml,/gte="0"/);assert.match(xml,/reverse="1"/);
 opened.document.sheets[0]!.cells['1:1']=numeric(12);
 const edited=saveSheetsXlsx(bytes,opened.document);
 const after=new TextDecoder().decode(openOpc(edited).parts.get('xl/worksheets/sheet1.xml')!);
 assert.equal(after.match(/<conditionalFormatting\b.*?<\/conditionalFormatting>/gs)?.join(''),xml.match(/<conditionalFormatting\b.*?<\/conditionalFormatting>/gs)?.join(''));
 const session=new DocumentSession(opened.document);
 session.execute(replaceConditionalRule(session.snapshot(),'sheet-1',1,{type:'colorScale',ranges:[range(1,1,5)],thresholds:stops,colors:[yellow,green]}));
 session.execute(moveConditionalRule(session.snapshot(),'sheet-1',7,-1));
 session.execute(removeConditionalRule(session.snapshot(),'sheet-1',3));
 const saved=saveSheetsXlsx(bytes,session.snapshot().document as SheetsDocument);
 assert.deepEqual(openSheetsXlsx(saved,d.documentId).document.sheets[0]!.conditionalRules,(session.snapshot().document as SheetsDocument).sheets[0]!.conditionalRules);
 assert.throws(()=>writeLegacyXls(d),/conditional/i);
});
test('M41 rule edits validate formula profile and rebase absolute references/names; guard relative structural splits',()=>{
 const d=fixture();d.definedNames=[{name:'Limit',source:'=20'}];const s=new DocumentSession(d);
 s.execute(addConditionalRule(s.snapshot(),'sheet-1',{type:'expression',ranges:[range(2,2,2)],formula:'=Data!$A$1>Limit',style:{fill:red}}));
 s.execute(insertRows(s.snapshot(),'sheet-1',1));
 let r=(s.snapshot().document as SheetsDocument).sheets[0]!.conditionalRules![0]!;
 assert.equal(r.ranges[0]!.row,3);assert.ok(r.type==='expression'&&r.formula.includes('$A$2'));
 s.execute(renameSheet(s.snapshot(),'sheet-1','New Data'));r=(s.snapshot().document as SheetsDocument).sheets[0]!.conditionalRules![0]!;assert.ok(r.type==='expression'&&r.formula.includes('New Data'));
 s.execute(changeDefinedName(s.snapshot(),{name:'Limit'},{name:'NewLimit',source:'=20'}));r=(s.snapshot().document as SheetsDocument).sheets[0]!.conditionalRules![0]!;assert.ok(r.type==='expression'&&r.formula.includes('NewLimit'));
 s.execute(addConditionalRule(s.snapshot(),'sheet-1',{type:'expression',ranges:[range(1,3,3)],formula:'=A1>0',style:{fill:red}}));
 assert.throws(()=>insertRows(s.snapshot(),'sheet-1',2),/relative conditional/i);
 assert.throws(()=>addConditionalRule(s.snapshot(),'sheet-1',{type:'expression',ranges:[range(1,4)],formula:'=UNKNOWN(1)',style:{fill:red}}),/unsupported/i);
 assert.throws(()=>addConditionalRule(s.snapshot(),'sheet-1',{type:'expression',ranges:[range(1,4,5000)],formula:'=TRUE',style:{fill:red}}),/budget/i);
 validateCatalogs();
});
