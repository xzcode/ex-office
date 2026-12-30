// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument} from '@office-ex/core';
import {WorkbookCalculator,summarizeSelection,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {StableSum,StableMoments,StablePairedMoments,interpolate} from '../packages/sheets/src/numerical-stability.js';
const n=(value:number)=>({kind:'number' as const,value});
const s=(value:string)=>({kind:'string' as const,value});
const f=(source:string)=>({kind:'formula' as const,source});
const near=(actual:number,expected:number,tolerance=2e-14)=>assert.ok(Math.abs(actual-expected)<=Math.max(Number.MIN_VALUE,Math.abs(expected)*tolerance),actual+' != '+expected);
test('M53 exact sum rounds once, handles cancellation and finite means without intermediate overflow',()=>{
 for(const terms of [[1e16,1,-1e16],[1e308,1e-300,-1e308],[1e308,-1e308,1e-300],[Number.MAX_VALUE,Number.MAX_VALUE,-Number.MAX_VALUE]]){
  const sum=new StableSum();for(const x of terms)sum.add(x);
  assert.equal(sum.value,terms[1]===Number.MAX_VALUE?Number.MAX_VALUE:terms.includes(1)?1:1e-300);
 }
 const huge=new StableSum();huge.add(Number.MAX_VALUE);huge.add(Number.MAX_VALUE);assert.equal(huge.value,Infinity);assert.equal(huge.mean(2),Number.MAX_VALUE);
 const tie=new StableSum();tie.add(1);tie.add(2**-53);assert.equal(tie.value,1);tie.add(2**-53);assert.equal(tie.value,1+2**-52);
 const sub=new StableSum();sub.add(Number.MIN_VALUE);assert.equal(sub.mean(2),0);sub.add(Number.MIN_VALUE);sub.add(Number.MIN_VALUE);assert.equal(sub.mean(2),2*Number.MIN_VALUE);
 const negative=new StableSum();negative.add(-Number.MIN_VALUE);assert.equal(negative.mean(2),-0);
 const invalid=new StableSum();invalid.add(Infinity);assert.ok(Number.isNaN(invalid.value));
});
test('M53 shifted and scaled moments keep representable variance, deviation and covariance',()=>{
 const m=new StableMoments();for(const x of [1e15,1e15+1,1e15+2,1e15+3])m.add(x);
 assert.equal(m.mean,1e15+1.5);near(m.variance(3),5/3);near(m.deviation(3),Math.sqrt(5/3));
 const extreme=new StableMoments();extreme.add(-1e200);extreme.add(1e200);assert.equal(extreme.variance(2),Infinity);near(extreme.deviation(2),1e200);
 const tiny=new StableMoments();tiny.add(-1e-200);tiny.add(1e-200);assert.equal(tiny.variance(2),0);near(tiny.deviation(2),1e-200);
 const boundary=new StableMoments();for(const x of [2**50-1,2**50,2**50+1])boundary.add(x);near(boundary.variance(2),1);
 const pairs=new StablePairedMoments();for(let i=0;i<5;i++)pairs.add(1e14+i,-1e14+3*i);
 near(pairs.covariance(4),7.5);near(pairs.slope,3);near(pairs.correlation(),1);assert.equal(pairs.predict(1e14+8),-1e14+24);
 const cross=new StablePairedMoments();cross.add(-1e200,-1e-200);cross.add(1e200,1e-200);near(cross.covariance(2),1);near(cross.correlation(),1);
 assert.equal(interpolate(-Number.MAX_VALUE,Number.MAX_VALUE,.5),0);assert.equal(interpolate(Number.MAX_VALUE,Number.MAX_VALUE,.5),Number.MAX_VALUE);
});
test('M53 worksheet families, sparse dependency recalculation, native XLSX/XLS caches and selection stats',()=>{
 const d=createDocument('sheets','m53-stability'),sh=d.sheets[0]!,id=sh.id;
 for(const [i,v]of [1e15,1e15+1,1e15+2,1e15+3].entries())sh.cells[(i+1)+':1']={value:n(v)};
 for(const [i,v]of [1e16,1,-1e16].entries())sh.cells[(i+1)+':2']={value:n(v)};
 for(const [i,v]of [1e200,-1e200].entries())sh.cells[(i+1)+':3']={value:n(v)};
 for(let i=1;i<=4;i++){sh.cells[i+':4']={value:n(-1e14+3*(i-1))};sh.cells[i+':5']={value:s('match')};}
 sh.cells['1:7']={value:f('=SUM(B1:B3)')};sh.cells['2:7']={value:f('=VAR(A1:A4)')};sh.cells['3:7']={value:f('=STDEVP(C1:C2)')};
 const calculator=new WorkbookCalculator(),r=calculator.calculate(d);
 const evaluate=(expression:string,expected:number,tolerance=2e-14)=>{
  const v=r.evaluate(id,expression);assert.equal(v.state,'valid',expression);assert.equal(v.value?.kind,'number',expression);
  near((v.value as {value:number}).value,expected,tolerance);
 };
 for(const [expression,expected]of [
  ['=SUM(B:B)',1],['=AVERAGE(B1:B3)',1/3],['=SUMPRODUCT(B1:B3)',1],['=SUMIF(E1:E3,"match",B1:B3)',1],['=AVERAGEIFS(B1:B3,E1:E3,"match")',1/3],
  ['=VAR(A1:A4)',5/3],['=VAR.P(A1:A4)',1.25],['=STDEV.S(A1:A4)',Math.sqrt(5/3)],['=VARA(A1:A4)',5/3],
  ['=SUBTOTAL(10,A1:A4)',5/3],['=AGGREGATE(7,4,A1:A4)',Math.sqrt(5/3)],['=SUBTOTAL(9,B1:B3)',1],
  ['=STDEVP(C1:C2)',1e200],['=STDEVPA(C1:C2)',1e200],['=AVERAGE({1e308;1e308})',1e308],
  ['=COVARIANCE.S(A1:A4,D1:D4)',5],['=CORREL(A1:A4,D1:D4)',1],['=SLOPE(D1:D4,A1:A4)',3],
  ['=FORECAST.LINEAR(1000000000000005,D1:D4,A1:A4)',-1e14+15],
  ['=PERCENTILE.INC({-1e308;1e308},0.5)',0],['=AGGREGATE(12,4,{1e308;1e308})',1e308],
  ['=DEVSQ(A1:A4)',5],['=AVEDEV(A1:A4)',1]
 ] as const)evaluate(expression,expected);
 assert.deepEqual(r.evaluate(id,'=VARP(C1:C2)').value,{kind:'error',value:'#NUM!'});
 assert.deepEqual(r.evaluate(id,'=SUMPRODUCT({1e308;#N/A},{1e308;1})').value,{kind:'error',value:'#N/A'});
 const selection=summarizeSelection(d,id,{row:1,column:1,rowCount:4,columnCount:1});
 near(selection.sampleDeviation!,Math.sqrt(5/3));assert.equal(selection.mean,1e15+1.5);
 const next=structuredClone(d);next.sheets[0]!.cells['2:2']={value:n(7)};
 assert.deepEqual(calculator.calculate(next).get(id,1,7).value,n(7));
 const before=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,1)));
 const after=applyCalculationUpdate(before,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(before,next,2)));
 assert.deepEqual(new WorkbookCalculator().calculate(after.document).get(id,1,7).value,n(7));
 for(const kind of ['xlsx','xls']){
  const o=kind==='xlsx'?openSheetsXlsx(writeSheetsXlsx(next),next.documentId):openLegacyXls(writeLegacyXls(next),next.documentId);
  const cache=new Map(o.cachedValues),sid=o.document.sheets[0]!.id;assert.deepEqual(cache.get(sid+'!1:7'),n(7));
  near((cache.get(sid+'!2:7') as {value:number}).value,5/3);near((cache.get(sid+'!3:7') as {value:number}).value,1e200);
 }
});

