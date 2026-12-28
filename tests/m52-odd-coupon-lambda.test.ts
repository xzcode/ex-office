// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,BIFF8_FUNCTION_IDS,formulaToXlsx,formulaFromXlsx,formulaFunctionInfo,functionArgumentFields} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {M52_FINANCE_FUNCTIONS} from '../packages/sheets/src/m52-finance-catalog.js';
const number=(value:number)=>({kind:'number' as const,value});
const bool=(value:boolean)=>({kind:'boolean' as const,value});
const text=(value:string)=>({kind:'string' as const,value});
const fx=(source:string):CellValue=>({kind:'formula',source});
const err=(value:'#VALUE!'|'#NUM!')=>({kind:'error' as const,value});
function close(v:CellValue|undefined,x:number,label:string,tolerance=3e-9){
 assert.equal(v?.kind,'number',label+' '+JSON.stringify(v));
 if(v?.kind==='number')assert.ok(Math.abs(v.value-x)<=Math.max(1e-10,Math.abs(x)*tolerance),label+': '+v.value+' != '+x);
}
const first='DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1)';
const longFirst='DATE(2023,11,15),DATE(2026,7,15),DATE(2023,10,15),DATE(2024,7,15)';
const longLast='DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15)';
const shortLast='DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24)';
const base='DATE(2024,1,15),DATE(2024,7,15),DATE(2025,4,15)';
const amor='2400,DATE(2008,8,19),DATE(2008,12,31),300';
const regularFirst=(rate:number,yieldRate:number,firstFraction:number,remaining:number,accrual:number,periods:number)=>{
 let value=100*rate/2*firstFraction/(1+yieldRate/2)**remaining;
 for(let i=1;i<=periods;i++)value+=(100*rate/2+(i===periods?100:0))/(1+yieldRate/2)**(remaining+i);
 return value-100*rate/2*accrual;
};
// Published Microsoft examples plus independently expanded cash-flow
// equations and day counts, not a live reference Excel evaluation.
const finance:readonly [string,number][]=[
 ['=ACCRINT(DATE(2008,3,1),DATE(2008,9,1),DATE(2008,5,1),0.1,1000,2,0)',50*60/180],
 ['=ACCRINT(DATE(2008,3,5),DATE(2008,9,1),DATE(2008,5,1),0.1,1000,2,0,FALSE)',50*56/180],
 ['=ACCRINT(DATE(2008,4,5),DATE(2008,9,1),DATE(2008,5,1),0.1,1000,2,0,TRUE)',50*26/180],
 ['=ACCRINT('+base+',0.1,1000,2,0,TRUE)',125],
 ['=ACCRINT('+base+',0.1,1000,2,0,FALSE)',75],
 ['=ACCRINT('+base+',0.1,,2,0)',125],
 ['=ACCRINT(DATE(2024,1,15),DATE(2024,7,15),DATE(2024,4,15),0.1,1000,2,1)',50*91/182],
 ['=AMORLINC('+amor+',0,0.15,1)',360*134/366],
 ['=AMORLINC('+amor+',1,0.15,1)',360],
 ['=AMORLINC('+amor+',6,0.15,1)',2100-360*134/366-5*360],
 ['=AMORLINC('+amor+',7,0.15,1)',0],
 ['=AMORDEGRC('+amor+',0,0.15,1)',330],
 ['=AMORDEGRC('+amor+',1,0.15,1)',776],
 ['=AMORDEGRC('+amor+',2,0.15,1)',485],
 ['=ODDFPRICE('+first+',0.0785,0.0625,100,2,1)',regularFirst(.0785,.0625,137/181,110/181,27/181,24)],
 ['=ODDFYIELD('+first+',0.0575,84.5,100,2,0)',.07724554159776746],
 ['=ODDFPRICE('+longFirst+',0.06,0.08,100,2,0)',regularFirst(.06,.08,1.5,4/3,1/6,4)],
 ['=ODDLPRICE('+longLast+',0.0375,0.0405,100,2,0)',(100+1.875*240/180)/(1+.0405/2*128/180)-1.875*112/180],
 ['=ODDLYIELD('+shortLast+',0.0375,99.875,100,2,0)',((100+1.875*171/180)/(99.875+1.875*116/180)-1)*2/(55/180)],
];
test('M52g seven irregular coupon/depreciation functions and both date systems',()=>{
 assert.equal(availableFormulaFunctions().length,476);assert.equal(Object.keys(BIFF8_FUNCTION_IDS).length,227);
 for(const spec of M52_FINANCE_FUNCTIONS.slice(14)){
  assert.equal(formulaFunctionInfo(spec.name)?.example,spec.example);
  assert.equal(formulaFromXlsx(formulaToXlsx(spec.example)),spec.example);
 }
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','odd-'+system);d.dateSystem=system;
  const r=new WorkbookCalculator().calculate(d),id=d.sheets[0]!.id;
  for(const [source,expected]of finance)close(r.evaluate(id,source).value,expected,source);
  assert.equal(Math.round((r.evaluate(id,'=ODDFPRICE('+first+',0.0785,0.0625,100,2,1)').value as {value:number}).value*100),11360);
 }
 assert.deepEqual(functionArgumentFields('ACCRINT',8).map(f=>f.kind),['date','date','date','number','number','number','number','logical']);
});
test('M52g independently expanded long/short coupon pricing and inverse yields',()=>{
 const d=createDocument('sheets','inverse-odd'),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 for(const [a,price,yieldName]of [[first,'ODDFPRICE','ODDFYIELD'],[longFirst,'ODDFPRICE','ODDFYIELD'],[longLast,'ODDLPRICE','ODDLYIELD'],[shortLast,'ODDLPRICE','ODDLYIELD']] as const){
  for(const basis of [0,1,4])for(const y of [0,.025,.08,.3]){
   const priceFormula=price+'('+a+',0.06,'+y+',100,2,'+basis+')';
   const f='='+yieldName+'('+a+',0.06,'+priceFormula+',100,2,'+basis+')';
   close(r.evaluate(id,f).value,y,f);
  }
 }
});
test('M52g invalid domain and deliberately guarded financial profiles',()=>{
 const d=createDocument('sheets','odd-errors'),r=new WorkbookCalculator().calculate(d),id=d.sheets[0]!.id;
 for(const [f,e]of [
 ['=ACCRINT('+base+',0,1000,2,0)','#NUM!'],
 ['=ACCRINT('+base+',0.1,1000,3,0)','#NUM!'],
 ['=ACCRINT('+base+',0.1,1000,2,5)','#NUM!'],
 ['=AMORLINC('+amor+',-1,0.15,1)','#NUM!'],
 ['=AMORDEGRC('+amor+',1,0.22,1)','#NUM!'],
 ['=ODDFPRICE('+first+',0.06,-0.01,100,2,0)','#NUM!'],
 ['=ODDFYIELD('+first+',0.06,0,100,2,0)','#NUM!'],
 ['=ODDLPRICE('+longLast+',0.06,0.08,100,3,0)','#NUM!'],
 ['=ODDLYIELD(DATE(2024,1,1),DATE(2025,1,1),DATE(2024,2,1),0.06,100,100,2)','#NUM!']
 ] as const)assert.deepEqual(r.evaluate(id,f).value,err(e),f);
 for(const f of ['=ODDFPRICE('+first+',0.06,0.08,100,2,2)','=ODDLPRICE('+longLast+',0.06,0.08,100,2,3)','=AMORDEGRC('+amor+',6,0.15,1)','=AMORLINC(2400,DATE(2008,8,19),DATE(2009,12,31),300,1,0.15,1)'])assert.equal(r.evaluate(id,f).state,'unsupported',f);
});
test('M52g ISOMITTED distinguishes explicit omissions, provided blanks/zero and nested forwarding',()=>{
 const d=createDocument('sheets','omissions'),s=d.sheets[0]!,id=s.id;
 d.definedNames=[{name:'OptionalAdd',source:'=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))'}];
 const r=new WorkbookCalculator().calculate(d);
 const cases:readonly [string,CellValue][]=[
 ['=LAMBDA(x,y,IF(ISOMITTED(y),"Missing second argument",x+y))(1,)',text('Missing second argument')],
 ['=LAMBDA(x,y,ISOMITTED(y))(1,)',bool(true)],
 ['=LAMBDA(x,y,ISOMITTED(y))(1,0)',bool(false)],
 ['=LAMBDA(x,y,ISOMITTED(y))(1,"")',bool(false)],
 ['=LAMBDA(x,y,ISOMITTED(y))(1,A1)',bool(false)],
 ['=LAMBDA(x,y,ISOMITTED(x))(,1)',bool(true)],
 ['=LAMBDA(x,y,LAMBDA(z,ISOMITTED(z))(y))(1,)',bool(true)],
 ['=LAMBDA(x,y,LET(z,y,ISOMITTED(z)))(1,)',bool(true)],
 ['=LAMBDA(x,y,LET(y,0,ISOMITTED(y)))(1,)',bool(false)],
 ['=OptionalAdd(5,)',number(5)],
 ['=OptionalAdd(5,3)',number(8)],
 ['=OptionalAdd(5)',err('#VALUE!')],
 ['=LAMBDA(x,y,ISOMITTED(y))(1,2,3)',err('#VALUE!')],
 ['=ISOMITTED(0)',bool(false)],
 ['=ISOMITTED(A1)',bool(false)],
 ];
 for(const [source,value]of cases)assert.deepEqual(r.evaluate(id,source).value,value,source);
 const f='=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(1,)';assert.equal(formulaFromXlsx(formulaToXlsx(f)),f);
 assert.match(formulaToXlsx(f),/_xlfn\.ISOMITTED/);
});
test('M52g native XLSX finance caches, lambda omission source, named lambda and two date systems',()=>{
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','odd-native-'+system);d.dateSystem=system;const s=d.sheets[0]!;
  d.definedNames=[{name:'OptionalAdd',source:'=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))'}];
  for(const [i,[source]]of finance.entries())s.cells[(i+1)+':1']={value:fx(source)};
  s.cells['1:3']={value:fx('=OptionalAdd(5,)')};s.cells['2:3']={value:fx('=LAMBDA(x,y,IF(ISOMITTED(y),"omitted",x+y))(1,)')};
  const bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId),cache=new Map(o.cachedValues);
  for(const [i,[source,expected]]of finance.entries())close(cache.get(s.id+'!'+(i+1)+':1'),expected,source);
  assert.deepEqual(cache.get(s.id+'!1:3'),number(5));assert.deepEqual(cache.get(s.id+'!2:3'),text('omitted'));
  assert.deepEqual(o.document.definedNames,d.definedNames);assert.deepEqual(o.document.sheets[0]!.cells,s.cells);
  assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 }
});
