// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,dateToSerial,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {discountedValue,loanPayment,loanPeriods,loanInterest,presentValue,futureValue,solveCashflowRate,solveAnnuityRate,modifiedRate} from '../packages/sheets/src/financial-stability.js';
const n=(value:number):CellValue=>({kind:'number',value}),f=(source:string):CellValue=>({kind:'formula',source});
const near=(actual:number,expected:number,tolerance=4e-12,absolute=Number.MIN_VALUE)=>assert.ok(Math.abs(actual-expected)<=Math.max(absolute,Math.abs(expected)*tolerance),actual+' != '+expected);
const tick=()=>{};
test('M53 finance stable payment, present value, periods and discounting at limiting rates',()=>{
 near(loanPayment(.5,2000,100,0,0),-50);
 near(presentValue(.5,2000,-50,0,0),100);
 near(loanPayment(1e-16,1,1e308,-1e308,0),-1e292,3e-14);
 near(loanPeriods(1e-16,-100,1000,0,0),10,2e-14);
 near(loanPeriods(0,-1e308,1e308,1e308,0),2);
 near(loanPayment(0,2,1e308,1e308,0),-1e308,3e-13);
 near(discountedValue([1e308,1e-300,-1e308],undefined,0,1,tick),1e-300);
 near(discountedValue([1,-1],undefined,1e-16,1,tick),1e-16,2e-14);
 near(discountedValue([1e-300],[400],-.9,0,tick),1e100,2e-12);
 near(discountedValue([1e300],[400],9,0,tick),1e-100,2e-12);
 near(modifiedRate([-1e300,0,1e-300],0,0,tick),-1);
 for(const rate of [-.025,0,1e-12,.007,.1])for(const type of [0,1]){
  const period=8,nper=24,pv=125000,fv=-1000,pmt=loanPayment(rate,nper,pv,fv,type);
  near(presentValue(rate,nper,pmt,fv,type),pv,5e-12);
  near(futureValue(rate,nper,pmt,pv,type),fv,5e-12);
  near(loanPeriods(rate,pmt,pv,fv,type),nper,5e-12);
  const r=rate===0?0:Math.log1p(rate);
  const balance=pv*Math.exp((period-1)*r)+pmt*(rate===0?period-1:Math.expm1((period-1)*r)/rate)*(1+rate*type);
  near(loanInterest(rate,period,nper,pv,fv,type,pmt),-balance*rate/(1+rate*type),5e-12,1e-12);
 }
});
test('M53 bracketed single-root convergence: poor guesses, extreme rates and near-zero residual',()=>{
 for(const [flows,want,guess]of [
  [[-100,1],-.99,.5], [[-1,1e12+1],1e12,-.75],
  [[-1,1+1e-12],(1+1e-12)-1,.1], [[-1,1-1e-12],(1-1e-12)-1,1],
  [[-100,0,121],.1,-.95], [[-100,0,121],.1,1e30],
  [[-1e-250,1.25e-250],.25,-.9],
 ] as const)near(solveCashflowRate(flows,undefined,guess,tick),want,3e-11,1e-18);
 near(solveCashflowRate([-100,0,121],[0,1,2],.1,tick),.1);
 near(solveAnnuityRate(1200,0,1,-1.000000001,0,10,tick),Math.expm1(Math.log1p(1.000000001-1)/1200),3e-10,1e-23);
 near(solveAnnuityRate(1000,-10,10000,0,0,.1,tick),0);
 for(const rate of [-.05,1e-9,.03,.7]){
  const pmt=loanPayment(rate,36,10000,0,1);
  near(solveAnnuityRate(36,pmt,10000,0,1,100,tick),rate,3e-8,2e-15);
 }
 assert.ok(Number.isNaN(solveCashflowRate([-100,121],undefined,-1,tick)));
});
test('M53 worksheet native finance formulas and cache updates retain explicit unsupported/error boundaries',()=>{
 for(const system of ['1900','1904'] as const){
  const d=createDocument('sheets','finance-stability-'+system);d.dateSystem=system;const sh=d.sheets[0]!,id=sh.id;
  for(const [i,x]of [1e16,1,-1e16].entries())sh.cells[(i+1)+':1']={value:n(x)};
  for(const [i,x]of [-100,0,121].entries()){sh.cells[(i+1)+':2']={value:n(x)};sh.cells[(i+1)+':3']={value:n(dateToSerial(2021+i,1,1,system))};}
  const formulas=['=NPV(0,A1:A3)','=IRR(B1:B3,-0.95)','=RATE(2,0,100,-121,0,-0.95)','=XIRR(B1:B3,C1:C3,-0.95)','=XNPV(0,A1:A3,C1:C3)','=PMT(0.5,2000,100)','=NPER(1e-16,-100,1000)'];
  const expected=[1,.1,.1,.1,1,-50,10];
  for(const [i,source]of formulas.entries())sh.cells[(i+1)+':5']={value:f(source)};
  const calculator=new WorkbookCalculator(),r=calculator.calculate(d);
  for(const [i,v]of expected.entries()){const result=r.get(id,i+1,5);assert.equal(result.state,'valid',formulas[i]);near((result.value as {value:number}).value,v,3e-12);}
  assert.equal(r.evaluate(id,'=IRR({-100;200;-90})').state,'unsupported');
  assert.equal(r.evaluate(id,'=RATE(2,50,100,-200)').state,'unsupported');
  assert.deepEqual(r.evaluate(id,'=RATE(1,-100,100,0,1)').value,{kind:'error',value:'#NUM!'});
  assert.deepEqual(r.evaluate(id,'=IRR({1;2;3})').value,{kind:'error',value:'#NUM!'});
  assert.deepEqual(r.evaluate(id,'=NPV(-1,1)').value,{kind:'error',value:'#DIV/0!'});
  const bond='DATE(2024,2,15),DATE(2026,11,15),0.06';
  const y=r.evaluate(id,'=YIELD('+bond+',PRICE('+bond+',1e-13,100,2,0),100,2,0)').value;
  assert.equal(y?.kind,'number');near((y as {value:number}).value,1e-13,1e-3,1e-17);
  const single='DATE(2024,2,15),DATE(2024,5,15),0.06';
  const sy=r.evaluate(id,'=YIELD('+single+',PRICE('+single+',1e-12,100,2,0),100,2,0)').value;
  assert.equal(sy?.kind,'number');near((sy as {value:number}).value,1e-12,1e-3,1e-16);
  const next=structuredClone(d);next.sheets[0]!.cells['2:1']={value:n(7)};
  assert.deepEqual(calculator.calculate(next).get(id,1,5).value,n(7));
  const previous=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,1)));
  const delta=unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(previous,next,2));
  assert.deepEqual(new WorkbookCalculator().calculate(applyCalculationUpdate(previous,delta).document).get(id,1,5).value,n(7));
  const bytes=writeSheetsXlsx(d),edited=saveSheetsXlsx(bytes,next),opened=openSheetsXlsx(edited,d.documentId),cache=new Map(opened.cachedValues),sid=opened.document.sheets[0]!.id;
  assert.deepEqual(cache.get(sid+'!1:5'),n(7));assert.deepEqual(cache.get(sid+'!5:5'),n(7));
  near((cache.get(sid+'!2:5') as {value:number}).value,.1);
  const legacy=structuredClone(next);for(const row of [4,5])delete legacy.sheets[0]!.cells[row+':5'];
  const old=openLegacyXls(writeLegacyXls(legacy),legacy.documentId),oc=new Map(old.cachedValues),oid=old.document.sheets[0]!.id;
  assert.deepEqual(oc.get(oid+'!1:5'),n(7));near((oc.get(oid+'!2:5') as {value:number}).value,.1);
 }
});

