// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type Cell,type CellValue} from '@office-ex/core';
import {TARGET_LOCALES} from '@office-ex/i18n';
import {parseCellInput,cellFromInput,formatCellValue,dateToSerial,regionalCurrencyFormat,regionalNumericSource,localizeFormula,parseFormula,serializeFormula,WorkbookCalculator,pasteTsv,setCells} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';

const num=(value:number):Extract<CellValue,{kind:'number'}>=>({kind:'number',value});
const regional=(locale:string)=>({mode:'regional' as const,locale});
const locales=[...TARGET_LOCALES.map(x=>x[0]),'en-GB','en-AU','en-MY','zh-HK','pt-PT','de-CH','ar-EG-u-nu-arab'];
const expectedDate=dateToSerial(2024,11,27);
test('M51 explicit regional numeric, grouping, date and percent profiles across all 22 target locales and seven region variants',()=>{
 for(const locale of locales){
  const opt=regional(locale);
  const formatted=new Intl.NumberFormat(locale,{minimumFractionDigits:2,maximumFractionDigits:2}).format(1234567.25);
  assert.deepEqual(parseCellInput(formatted,{...opt,type:'number'}),num(1234567.25),locale+' number '+formatted);
  const neg=new Intl.NumberFormat(locale,{minimumFractionDigits:2,maximumFractionDigits:2}).format(-1234567.25);
  assert.deepEqual(parseCellInput(neg,{...opt,type:'number'}),num(-1234567.25),locale+' negative '+neg);
  const pct=new Intl.NumberFormat(locale,{style:'percent',maximumFractionDigits:2}).format(.125);
  assert.deepEqual(parseCellInput(pct,{...opt,type:'number'}),num(.125),locale+' percent '+pct);
  assert.equal(cellFromInput(pct,opt).numberFormat,'0.00%',locale);
  const date=new Intl.DateTimeFormat(locale,{calendar:'gregory',timeZone:'UTC',year:'numeric',month:'numeric',day:'numeric'}).format(new Date(Date.UTC(2024,10,27)));
  assert.deepEqual(parseCellInput(date,{...opt,type:'date'}),num(expectedDate),locale+' date '+date);
  const clock=new Intl.DateTimeFormat(locale,{calendar:'gregory',timeZone:'UTC',hour:'numeric',minute:'2-digit',second:'2-digit',hour12:true}).format(new Date(Date.UTC(2024,0,1,13,23,45)));
  assert.deepEqual(parseCellInput(clock,{...opt,type:'time'}),num((13*3600+23*60+45)/86400),locale+' clock '+clock);
  for(const v of [-1234.5,0,1.23e-15,1.23e21]){
   assert.deepEqual(parseCellInput(regionalNumericSource(v,locale),{...opt,type:'number'}),num(v),locale+' raw numeric editor');
  }
 }
});
test('M51 strict malformed grouping, separators, ambiguous and invalid dates',()=>{
 for(const [locale,value]of [['en-US','12,34.5'],['de-DE','1.23,4'],['hi-IN','1,234,567.25'],['fr-FR','12 34,5'],['ar-EG-u-nu-arab','١٢٣.٥'],['en-US','1\u20692']]){
  assert.throws(()=>parseCellInput(value,{...regional(locale),type:'number'}),locale+' '+value);
 }
 assert.throws(()=>parseCellInput('31/12/24',{...regional('en-GB'),type:'date'}));
 assert.throws(()=>parseCellInput('31/02/2024',{...regional('en-GB'),type:'date'}));
 assert.throws(()=>parseCellInput('31/12/2024',{type:'date'}));
 assert.throws(()=>parseCellInput('25:00',{...regional('en-GB'),type:'time'}));
 assert.deepEqual(parseCellInput('1/2/24',regional('en-GB')),{kind:'string',value:'1/2/24'});
 assert.deepEqual(parseCellInput("'31/12/2024",{...regional('en-GB'),type:'date'}),{kind:'string',value:'31/12/2024'});
 assert.deepEqual(parseCellInput('1900-02-29',{type:'date'}),num(60));
 assert.deepEqual(parseCellInput('1904-01-01',{type:'date',dateSystem:'1904'}),num(0));
 assert.throws(()=>parseCellInput('1903-12-31',{type:'date',dateSystem:'1904'}));
});
test('M51 explicit date and clock input retains preformatted cells and raw serials',()=>{
 const old:Cell={value:num(0),numberFormat:'dd/mm/yyyy hh:mm'};
 const opts=regional('en-GB');
 const d=cellFromInput('27/11/2024 1:23 PM',opts,old);
 assert.deepEqual(d.value,num(expectedDate+(13*60+23)/1440));assert.equal(d.numberFormat,old.numberFormat);
 assert.deepEqual(cellFromInput('42',opts,old).value,num(42));
 assert.equal(cellFromInput('=TODAY()',opts,old).numberFormat,old.numberFormat);
 const time=cellFromInput('1:23 PM',{...opts,inputHint:'time'});
 assert.deepEqual(time.value,num((13*60+23)/1440));assert.equal(time.numberFormat,'hh:mm:ss');
});
test('M51 currency presets preserve explicit unit, minor units, and numeric value across locale switches',()=>{
 for(const [locale,code]of [['en-US','USD'],['en-GB','GBP'],['de-DE','EUR'],['zh-CN','CNY'],['ms-MY','MYR'],['ja-JP','JPY'],['hi-IN','INR'],['ar','EGP']] as const){
  const p=regionalCurrencyFormat(locale);
  assert.equal(p.currency,code);
  const value=code==='JPY'?1234:1234.25;
  const displayed=formatCellValue(num(value),p.format,{locale});
  assert.ok(displayed.includes(code),locale+' '+displayed);
  assert.ok(formatCellValue(num(value),p.format,{locale:'en-US'}).includes(code));
  assert.deepEqual(cellFromInput(displayed,regional(locale),{value:num(0),numberFormat:p.format}).value,num(value),locale+' '+displayed);
  const independent=new Intl.NumberFormat(locale,{style:'currency',currency:code,currencyDisplay:'code'}).format(value);
  assert.deepEqual(parseCellInput(independent,{...regional(locale),type:'number',currency:code}),num(value),locale+' '+independent);
  assert.equal(cellFromInput('42',regional(locale),{value:num(0),numberFormat:p.format}).numberFormat,p.format);
 }
 assert.throws(()=>parseCellInput('USD 5',{...regional('ms-MY'),type:'number',currency:'MYR'}));
 assert.deepEqual(parseCellInput('USD 5',regional('en-US')),{kind:'string',value:'USD 5'});
 assert.equal(regionalCurrencyFormat('ja-JP').format.includes('.00'),false);
});
test('M51 localized aliases, Arabic numerals, literal text and identifiers normalize without mutation',()=>{
 for(const [locale,localized,canonical]of [
  ['es-ES','=SI(1,5>1;SUMA(2;3);0)','=IF(1.5>1,SUM(2,3),0)'],
  ['it-IT','=SOMMA(CONTA.NUMERI(1;2);ARROTONDA(1,25;1))','=SUM(COUNT(1,2),ROUND(1.25,1))'],
  ['ar-EG-u-nu-arab','=SUM(١٫٥,٢)+٢٥٪','=SUM(1.5,2)+25%'],
  ['ar-EG-u-nu-arab','=١٫٢E−٢','=1.2E-2'],
  ['de-DE','=SUMME(1,25;2)','=SUM(1.25,2)'],
  ['fr-FR','=SOMME(1,25;2)','=SUM(1.25,2)']
 ] as const){
  const ast=parseFormula(localized,regional(locale));
  assert.deepEqual(ast,parseFormula(canonical),locale);
  assert.deepEqual(parseFormula(localizeFormula(canonical,locale),regional(locale)),parseFormula(canonical),locale);
 }
 const source='=SUM(Sales1.2,1.5,"١٫٥,2",\'Data 1.2\'!A1)';
 const translated=localizeFormula(source,'de-DE');
 assert.match(translated,/SALES1\.2/i);assert.match(translated,/"١٫٥,2"/);
 assert.deepEqual(parseFormula(translated,regional('de-DE')),parseFormula(source));
});
test('M51 transactional paste and native XLSX/XLS retain raw numbers, date system and canonical formulas',()=>{
 const opts={...regional('de-DE'),dateSystem:'1904' as const};
 const d=createDocument('sheets','m51');d.dateSystem='1904';
 const s=new DocumentSession(d),id=d.sheets[0]!.id;
 s.execute(setCells(s.snapshot(),id,[
  {row:1,column:1,cell:{value:num(0),numberFormat:regionalCurrencyFormat('de-DE').format}},
  {row:1,column:2,cell:{value:num(0),numberFormat:'dd/mm/yyyy'}},
  {row:1,column:3,cell:{value:num(0),numberFormat:'General'}}
 ]));
 s.execute(pasteTsv(s.snapshot(),id,1,1,'1.234,50 EUR\t27.11.2024\t=SUMME(A1;1,5)',opts));
 const book=s.snapshot().document;if(book.kind!=='sheets')throw Error('wrong document');
 assert.deepEqual(book.sheets[0]!.cells['1:1'].value,num(1234.5));
 assert.deepEqual(book.sheets[0]!.cells['1:2'].value,num(expectedDate-1462));
 assert.deepEqual(book.sheets[0]!.cells['1:3'].value,{kind:'formula',source:'=SUM(A1,1.5)'});
 assert.deepEqual(new WorkbookCalculator().calculate(book).get(id,1,3).value,num(1236));
 for(const opened of [openSheetsXlsx(writeSheetsXlsx(book),'m51-xlsx'),openLegacyXls(writeLegacyXls(book),'m51-xls')]){
  assert.equal(opened.document.dateSystem,'1904');
  for(const k of ['1:1','1:2','1:3'])assert.deepEqual(opened.document.sheets[0]!.cells[k].value,book.sheets[0]!.cells[k].value,k);
 }
 s.undo();const restored=s.snapshot().document;if(restored.kind!=='sheets')throw Error('wrong document');
 assert.deepEqual(restored.sheets[0]!.cells['1:1'].value,num(0));
});
