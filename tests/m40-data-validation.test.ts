// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type SheetsDocument,type SheetValidationRule,type CellValue} from '@office-ex/core';
import {changeValidationRule,validationAt,validationListChoices,validateCellEditCommand,validateDataValidationProfile,setCells,pasteTsv,fillCells,copyCells,insertRows,renameSheet,dateToSerial,changeDefinedName,WorkbookCalculator} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';
const n=(value:number):CellValue=>({kind:'number',value}),t=(value:string):CellValue=>({kind:'string',value}),f=(source:string):CellValue=>({kind:'formula',source});
const at=(row:number,column:number,rowCount=1,columnCount=1)=>({row,column,rowCount,columnCount});
const rule=(type:SheetValidationRule['type'],range:ReturnType<typeof at>,formula1:string,extra:Partial<SheetValidationRule>={}):SheetValidationRule=>({type,ranges:[range],formula1,allowBlank:true,showDropdown:type==='list',showInputMessage:true,showErrorMessage:true,errorStyle:'stop',...type!=='list'&&type!=='custom'?{operator:'greaterThanOrEqual'}:{},...extra});
function fixture():SheetsDocument{
 const d=createDocument('sheets','m40-validation');d.sheets[0]!.name='Data';d.sheets[0]!.cells['1:5']={value:t('Red')};d.sheets[0]!.cells['2:5']={value:t('Blue')};d.sheets[0]!.cells['3:5']={value:n(7)};
 d.definedNames=[{name:'Choices',source:'=Data!$E$1:$E$3'}];
 return d;
}
function doc(session:DocumentSession){return session.snapshot().document as SheetsDocument;}
function check(session:DocumentSession,row:number,column:number,value:CellValue){
 const s=session.snapshot(),cmd=setCells(s,'sheet-1',[{row,column,cell:{value}}]);
 return validateCellEditCommand(s,cmd);
}
function add(session:DocumentSession,d:SheetValidationRule){session.execute(changeValidationRule(session.snapshot(),'sheet-1',undefined,d));}
test('M40 all seven validation types with operators, blanks, formulas and serial dates',()=>{
 const session=new DocumentSession(fixture());
 add(session,rule('whole',at(1,1),'=1',{operator:'between',formula2:'=10',allowBlank:false}));
 add(session,rule('decimal',at(2,1),'=0.5',{operator:'lessThan'}));
 add(session,rule('list',at(3,1),'="Red,Blue,7"'));
 add(session,rule('date',at(4,1),'='+dateToSerial(2026,1,1),{operator:'between',formula2:'='+dateToSerial(2026,12,31)}));
 add(session,rule('time',at(5,1),'=0.25',{operator:'between',formula2:'=0.75'}));
 add(session,rule('textLength',at(6,1),'=4',{operator:'lessThanOrEqual'}));
 add(session,rule('custom',at(7,1),'=AND(A7>0,A7<10)'));
 for(const [row,ok,bad]of [[1,n(8),n(8.5)],[2,n(0.25),n(0.5)],[3,t('red'),t('green')],[4,n(dateToSerial(2026,6,1)),n(dateToSerial(2025,1,1))],[5,n(0.5),n(0.9)],[6,t('abcd'),t('abcde')],[7,n(5),n(20)]] as const){
  assert.equal(check(session,row,1,ok).length,0,String(row));assert.equal(check(session,row,1,bad)[0]?.reason,'invalid',String(row));
 }
 assert.equal(check(session,1,1,f('=2+3')).length,0);
 assert.equal(check(session,1,1,f('=10/0'))[0]?.reason,'uncomputed');
 const s=session.snapshot();session.execute(setCells(s,'sheet-1',[{row:1,column:1,cell:{value:n(2)}}]));
 assert.equal(check(session,1,1,{kind:'blank'})[0]?.reason,'invalid');
});
test('M40 relative custom rules use candidate edits and correct anchor; atomic paste rejects invalid values',()=>{
 const s=new DocumentSession(fixture());
 add(s,rule('custom',at(1,1,3),'=A1>B1'));
 const snap=s.snapshot(),cmd=pasteTsv(snap,'sheet-1',1,1,'5\t2\n8\t7\n1\t2');
 const issues=validateCellEditCommand(snap,cmd);
 assert.deepEqual(issues.map(x=>[x.row,x.column,x.reason]),[[3,1,'invalid']]);
 assert.deepEqual(s.snapshot(),snap);
 const valid=pasteTsv(snap,'sheet-1',1,1,'5\t2\n8\t7\n3\t2');
 assert.equal(validateCellEditCommand(snap,valid).length,0);s.execute(valid);
 assert.equal(doc(s).sheets[0]!.cells['3:1']!.value.kind,'number');
});
test('M40 literal, range and named list choices preserve numeric and textual types',()=>{
 const s=new DocumentSession(fixture());
 add(s,rule('list',at(1,1),'=Choices'));add(s,rule('list',at(2,1),'=$E$1:$E$3'));add(s,rule('list',at(3,1),'="One,Two"'));
 for(const row of [1,2]){assert.deepEqual(validationListChoices(doc(s),'sheet-1',row,1),[t('Red'),t('Blue'),n(7)]);assert.equal(check(s,row,1,n(7)).length,0);assert.equal(check(s,row,1,t('BLUE')).length,0);assert.equal(check(s,row,1,t('green'))[0]?.reason,'invalid');}
 assert.deepEqual(validationListChoices(doc(s),'sheet-1',3,1),[t('One'),t('Two')]);
});
test('M40 warning/information returned for explicit confirmation; disabled alerts and unchanged invalid values remain editable',()=>{
 const s=new DocumentSession(fixture());add(s,rule('whole',at(1,1),'=10',{errorStyle:'warning'}));add(s,rule('whole',at(2,1),'=10',{errorStyle:'information'}));add(s,rule('whole',at(3,1),'=10',{showErrorMessage:false}));
 const snap=s.snapshot(),cmd=pasteTsv(snap,'sheet-1',1,1,'1\n2\n3');
 const issues=validateCellEditCommand(snap,cmd);assert.deepEqual(issues.map(i=>i.rule.errorStyle),['warning','information']);
 assert.equal(s.snapshot().revision,snap.revision);s.execute(cmd); // explicit acceptance by caller
 assert.equal(check(s,1,1,n(1)).length,0);assert.equal(check(s,3,1,n(4)).length,0);
 s.undo();assert.equal(doc(s).sheets[0]!.cells['1:1'],undefined);
});
test('M40 fill and copy destination validation, rule replacement, removal and undo',()=>{
 const s=new DocumentSession(fixture());s.execute(setCells(s.snapshot(),'sheet-1',[{row:1,column:1,cell:{value:n(3)}}]));
 add(s,rule('whole',at(2,1,2),'=5'));
 for(const cmd of [fillCells(s.snapshot(),'sheet-1',at(1,1,3),'down'),copyCells(s.snapshot(),'sheet-1',at(1,1),'sheet-1',2,1)])assert.equal(validateCellEditCommand(s.snapshot(),cmd)[0]?.row,2);
 s.execute(changeValidationRule(s.snapshot(),'sheet-1',0,rule('whole',at(2,1,2),'=2')));
 assert.equal(validateCellEditCommand(s.snapshot(),fillCells(s.snapshot(),'sheet-1',at(1,1,3),'down')).length,0);
 s.execute(changeValidationRule(s.snapshot(),'sheet-1',0,undefined));assert.equal(doc(s).sheets[0]!.dataValidations,undefined);s.undo();assert.equal(doc(s).sheets[0]!.dataValidations?.length,1);
});
test('M40 structural edits move constant/absolute rules and keep named list references; relative ambiguity guarded',()=>{
 const s=new DocumentSession(fixture());add(s,rule('list',at(2,1,2),'=Choices'));add(s,rule('list',at(2,2),'=Data!$E$1:$E$3'));
 s.execute(insertRows(s.snapshot(),'sheet-1',1));
 assert.deepEqual(doc(s).sheets[0]!.dataValidations![0]!.ranges,[at(3,1,2)]);
 assert.match(doc(s).sheets[0]!.dataValidations![1]!.formula1,/\$E\$2:\$E\$4/);
 s.execute(renameSheet(s.snapshot(),'sheet-1','Renamed'));assert.match(doc(s).sheets[0]!.dataValidations![1]!.formula1,/Renamed/);
 s.execute(changeDefinedName(s.snapshot(),{name:'Choices'},{name:'ChoicesNew',source:"='Renamed'!$E$2:$E$4"}));
 assert.equal(doc(s).sheets[0]!.dataValidations![0]!.formula1,'=ChoicesNew');
 add(s,rule('custom',at(8,1,2),'=A8>0'));assert.throws(()=>insertRows(s.snapshot(),'sheet-1',2),/relative data validation/i);
});
test('M40 native XLSX roundtrip retains rules, prompt, warning, inverse dropdown flag and unchanged XML',()=>{
 const d=fixture();d.sheets[0]!.dataValidations=[
 rule('list',at(1,1,3),'=Choices',{promptTitle:'Color',prompt:'Choose one',errorTitle:'Invalid',error:'Try again',errorStyle:'warning',showDropdown:false}),
 rule('whole',at(1,2),'=1',{operator:'between',formula2:'=9'}),
 rule('custom',at(2,2),'=B2>0'),
 ];
 const bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId);assert.deepEqual(o.document.sheets[0]!.dataValidations,d.sheets[0]!.dataValidations);assert.equal(o.native.conversionBlocked,true);
 const xml=new TextDecoder().decode(openOpc(bytes).parts.get('xl/worksheets/sheet1.xml')!);assert.match(xml,/showDropDown="1"/);assert.match(xml,/dataValidations count="3"/);
 assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 o.document.sheets[0]!.cells['4:1']={value:t('unrelated')};
 const out=saveSheetsXlsx(bytes,o.document),outXml=new TextDecoder().decode(openOpc(out).parts.get('xl/worksheets/sheet1.xml')!);
 assert.equal(outXml.match(/<dataValidations\b.*?<\/dataValidations>/s)?.[0],xml.match(/<dataValidations\b.*?<\/dataValidations>/s)?.[0]);
 assert.throws(()=>writeLegacyXls(d),/defined names|validation/i);
});
test('M40 rejects overlaps, unsupported formulas, relative multi-area and invalid inline limits',()=>{
 const d=fixture(),s=new DocumentSession(d);add(s,rule('list',at(1,1,3),'="A,B"'));
 assert.throws(()=>changeValidationRule(s.snapshot(),'sheet-1',undefined,rule('whole',at(3,1),'=1')),/overlapping/i);
 assert.throws(()=>changeValidationRule(s.snapshot(),'sheet-1',undefined,rule('custom',at(1,2),'=UNKNOWN(1)')),/unsupported/i);
 assert.throws(()=>changeValidationRule(s.snapshot(),'sheet-1',undefined,rule('custom',at(1,2),'=B1>0',{ranges:[at(1,2),at(3,2)]})),/relative/i);
 assert.throws(()=>changeValidationRule(s.snapshot(),'sheet-1',undefined,rule('list',at(1,2),'="'+('a'.repeat(256))+'"')),/inline/i);
 validateCatalogs();
});
