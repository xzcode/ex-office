// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,parseCellInput,dateToSerial,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {roundDecimal,decimalTextNumber} from '../packages/sheets/src/decimal-stability.js';
import {findTextPosition} from '../packages/sheets/src/text-search.js';
const n=(value:number):CellValue=>({kind:'number',value}),f=(source:string):CellValue=>({kind:'formula',source});
const error=(value:'#VALUE!'|'#NUM!'|'#N/A'):CellValue=>({kind:'error',value});
const literal=(s:string)=>'"'+s.replaceAll('"','""')+'"';
test('M53 decimal rounding and percent conversions avoid intermediate binary64 scaling',()=>{
 const d=createDocument('sheets','boundary-round'),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 for(const [source,expected]of [
  ['ROUND(4503599627370497,0)',4503599627370497],
  ['ROUND(-4503599627370497,0)',-4503599627370497],
  ['ROUND(-1.475,2)',-1.48],['ROUND(0.49999999999999994,0)',0],['ROUND(2.149,1)',2.1],['ROUND(-50.55,-2)',-100],
  ['ROUNDUP(31415.92654,-2)',31500],['ROUNDDOWN(-3.14159,1)',-3.1],
  ['TRUNC(-1.999,2)',-1.99],['ROUND(9.999999999999998,15)',9.999999999999998],
  ['ROUND(5e-324,323)',1e-323],['ROUNDDOWN(5e-324,323)',0],['ROUNDUP(-5e-324,310)',-1e-310],
  ['ROUND(1e308,300)',1e308],['ROUNDDOWN(1.5e308,-308)',1e308],
  ['NUMBERVALUE("2.500,27",",",".")',2500.27],['NUMBERVALUE(" 3 000 ")',3000],
  ['NUMBERVALUE("9%%")',.0009],['NUMBERVALUE("1e310%")',1e308],
  ['NUMBERVALUE("1e300"&REPT("%",200))',1e-100],
  ['NUMBERVALUE("1e300"&REPT("%",310))',1e-320],
  ['NUMBERVALUE("1e300"&REPT("%",400))',0],
  ['NUMBERVALUE("")',0],['VALUE("1e310%")',1e308],
  ['NUMBERVALUE("2.500,27",",decimal",".group")',2500.27],
 ] as const)assert.deepEqual(r.evaluate(id,'='+source).value,n(expected),source);
 for(const source of ['NUMBERVALUE("1e1,2")','NUMBERVALUE("1.2,3")','NUMBERVALUE("1.2.3")','NUMBERVALUE("","x","x")','NUMBERVALUE("%")'])
  assert.deepEqual(r.evaluate(id,'='+source).value,error('#VALUE!'),source);
 assert.deepEqual(r.evaluate(id,'=ROUNDUP(1,-309)').value,error('#NUM!'));
 assert.deepEqual(r.evaluate(id,'=NUMBERVALUE(REPT("%",32760)&"x")').value,error('#VALUE!'));
 assert.deepEqual(r.evaluate(id,'=FIXED(499.99999999999994,-3,TRUE)').value,{kind:'string',value:'0'});
 assert.deepEqual(r.evaluate(id,'=DOLLAR(499.99999999999994,-3)').value,{kind:'string',value:'$0'});
 assert.deepEqual(r.evaluate(id,'=NUMBERVALUE("1e310")').value,error('#NUM!'));
 assert.deepEqual(parseCellInput('1e310%'),n(1e308));
 assert.deepEqual(parseCellInput('1e310 %',{mode:'regional',locale:'en-US',type:'number'}),n(1e308));
 assert.equal(roundDecimal(1e-320,308,'down'),0);
 assert.equal(decimalTextNumber('1e100000000000000000000000000',-2),Infinity);
 assert.equal(decimalTextNumber('0e100000000000000000000000000',-2),0);
});
test('M53 complete formula date/time strings, AM/PM, clock component and calendar coercion in both date systems',()=>{
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','boundary-date-'+system);d.dateSystem=system;const id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
  const day=dateToSerial(2024,2,29,system),end=dateToSerial(2024,3,31,system),sample=dateToSerial(2011,8,22,system);
  const cases=[
   ['DATEVALUE("2024-02-29T23:59:59")',day],
   ['DATEVALUE("29-Feb-2024 6:35 AM")',day],
   ['DATEVALUE("22-August-2011 6:35 AM")',sample],
   ['TIMEVALUE("22-Aug-2011 6:35 AM")',(6*60+35)/1440],
   ['TIMEVALUE("2:24 AM")',.1],['TIMEVALUE("12:00 AM")',0],['TIMEVALUE("12:00 PM")',.5],
   ['TIMEVALUE("23:59:59.125")',(23*3600+59*60+59.125)/86400],
   ['VALUE("2024-02-29 6:00 PM")',day+.75],['VALUE("12:30 PM")',12.5/24],
   ['YEAR("29-Feb-2024")',2024],['MONTH("2024-02-29")',2],['DAY("2024-02-29T18:00:00")',29],
   ['HOUR("2024-02-29 6:30 PM")',18],['MINUTE("6:35 AM")',35],['SECOND("12:30:17 PM")',17],
   ['DAYS("1-MAR-2024 11:00 PM","29-FEB-2024 12:00 AM")',1],
   ['WEEKDAY("2024-02-29",2)',4],['EDATE("2024-01-31",1)',day],['EOMONTH("2024-02-29",1)',end],
   ['ISOWEEKNUM("2024-02-29")',9],['NETWORKDAYS("2024-02-26","2024-03-01")',5],
   ['WORKDAY("2024-02-23",1)',dateToSerial(2024,2,26,system)],
   ['NETWORKDAYS.INTL("2024-02-26","2024-03-01",1)',5],
   ['DATEDIF("2024-02-28","2024-03-01","D")',2],
   ['YEARFRAC("2024-02-29","2024-03-31",3)',31/365],
  ] as const;
  for(const [source,expected]of cases)assert.deepEqual(r.evaluate(id,'='+source).value,n(expected),system+' '+source);
  for(const source of ['DATEVALUE("2024-02-30")','TIMEVALUE("00:15 PM")','TIMEVALUE("13:00 AM")','TIMEVALUE("12:60")','DATEVALUE(45292)','TIMEVALUE(0.5)'])
   assert.deepEqual(r.evaluate(id,'='+source).value,error('#VALUE!'),source);
  for(const source of ['DATEVALUE("01/02/2024")','DATEVALUE("1-Jan")','DATEVALUE("1-Jan-24")','VALUE("01/02/2024")','DATEVALUE("2024-01-01T12:00:00Z")','TIMEVALUE("2024-01-01")','YEARFRAC("2023-01-01","2024-01-01",1)'])
   assert.equal(r.evaluate(id,'='+source).state,'unsupported',source);
  assert.deepEqual(r.evaluate(id,'=DATEVALUE("1900-02-29")').value,system==='1900'?n(60):error('#VALUE!'));
 }
});
test('M53 substring/wildcard search retains source coordinates and bounded long-text work',()=>{
 const d=createDocument('sheets','boundary-search'),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 for(const [source,expected]of [
  ['SEARCH("n","printer")',4],['SEARCH("base","database")',5],['SEARCH("Y","AYF0093.YoungMensApparel",8)',9],
  ['SEARCH("a?b*c","xxAxbZZc")',3],['SEARCH("*b?d","xxbZd")',1],
  ['SEARCH("a*b*c","aaaabzzc")',1],['SEARCH("~*","abc*def")',4],
  ['SEARCH("~~","a~b")',2],['SEARCH("~?","a?b")',2],['SEARCH("~x","a~xb")',2],
  ['SEARCH("?Z","a😀Z")',2],['FIND("Z","a😀Z")',3],['SEARCH("Z","aßZ")',3],
  ['FIND("A*","xA*y")',2],['FIND("","abc",4)',4],
  ['SEARCHB("~?","a?b")',2],['SEARCHB("a*b","xxab")',3],
  ['SEARCH("a*b","xabaabb",4)',4]
 ] as const)assert.deepEqual(r.evaluate(id,'='+source).value,n(expected),source);
 for(const source of ['SEARCH("x","abc")','FIND("A","abc")','SEARCH("a*b*c","xxaabb")','SEARCH("a","abc",4)'])
  assert.deepEqual(r.evaluate(id,'='+source).value,error('#VALUE!'),source);
 assert.equal(r.evaluate(id,'=SEARCHB("Z","a😀Z")').state,'unsupported');
 let steps=0;const tick=()=>{steps++;assert.ok(steps<200000,'search step budget');};
 assert.equal(findTextPosition('?Z','a'.repeat(30000)+'Z',0,true,true,tick),29999);
 assert.equal(findTextPosition('a'.repeat(2000)+'Z','a'.repeat(30000)+'Z',0,false,false,tick),28000);
 assert.ok(steps<200000);
 const large=createDocument('sheets','boundary-long'),sh=large.sheets[0]!;
 sh.cells['1:1']={value:{kind:'string',value:'a'.repeat(30000)+'Z'}};
 sh.cells['1:2']={value:f('=SEARCH("?Z",A1)')};
 sh.cells['2:2']={value:f('=FIND(REPT("a",2000)&"Z",A1)')};
 const calc=new WorkbookCalculator().calculate(large,{maxSteps:200000});
 assert.deepEqual(calc.get(sh.id,1,2).value,n(30000));assert.deepEqual(calc.get(sh.id,2,2).value,n(28001));
});
test('M53 boundary results recalculate and persist in native XLS/XLSX without rewriting source formulas',()=>{
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','boundary-cache-'+system);d.dateSystem=system;const s=d.sheets[0]!,id=s.id;
  s.cells['1:1']={value:{kind:'string',value:'29-Feb-2024 6:35 AM'}};
  s.cells['2:1']={value:{kind:'string',value:'prefixXYZ'}};
  s.cells['3:1']={value:n(4503599627370497)};
  s.cells['1:2']={value:f('=DATEVALUE(A1)')};
  s.cells['2:2']={value:f('=TIMEVALUE(A1)')};
  s.cells['3:2']={value:f('=SEARCH("?Z",A2)')};
  s.cells['4:2']={value:f('=ROUND(A3,0)')};
  s.cells['5:2']={value:f('=VALUE("1e310%")')};
  const c=new WorkbookCalculator(),old=c.calculate(d),expected=[dateToSerial(2024,2,29,system),(6*60+35)/1440,8,4503599627370497,1e308];
  for(const [i,v]of expected.entries())assert.deepEqual(old.get(id,i+1,2).value,n(v));
  const next=structuredClone(d);next.sheets[0]!.cells['1:1']={value:{kind:'string',value:'1-Mar-2024 12:30 PM'}};
  const after=c.calculate(next);assert.deepEqual(after.get(id,1,2).value,n(expected[0]!+1));assert.deepEqual(after.get(id,2,2).value,n(12.5/24));
  const p=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,1)));
  const q=applyCalculationUpdate(p,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(p,next,2)));
  assert.deepEqual(new WorkbookCalculator().calculate(q.document).get(id,1,2).value,n(expected[0]!+1));
  const bytes=writeSheetsXlsx(d),edited=saveSheetsXlsx(bytes,next);
  for(const o of [openSheetsXlsx(edited,d.documentId),openLegacyXls(writeLegacyXls(next),next.documentId)]){
   const sid=o.document.sheets[0]!.id,cache=new Map(o.cachedValues);
   assert.deepEqual(cache.get(sid+'!1:2'),n(expected[0]!+1));assert.deepEqual(cache.get(sid+'!2:2'),n(12.5/24));
   for(const row of [3,4,5])assert.deepEqual(cache.get(sid+'!'+row+':2'),n(expected[row-1]!));
   assert.equal(o.document.sheets[0]!.cells['1:2']!.value.kind,'formula');
  }
 }
});

