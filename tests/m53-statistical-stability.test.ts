// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
// Independent reference corpus generated offline with SciPy 1.17.0,
// mpmath 1.3.0 (110 decimal digits), and exact Python Fraction comparisons
// at binomial jumps. No scientific-library production dependency.
const oracle:readonly [string,number,number?,number?][]=[
 ['NORM.S.INV(5e-324)',-38.467405617144344,5e-13],
 ['NORM.S.INV(1e-300)',-37.0470962993612,5e-13],
 ['NORM.S.INV(1e-100)',-21.273453560965322,5e-13],
 ['NORM.S.INV(1e-30)',-11.464024688443613,5e-13],
 ['NORM.S.INV(.0001)',-3.7190164854556804,5e-13],
 ['NORM.S.INV(.49999999999999994)',-1.3914582123358836e-16,5e-13],
 ['NORM.S.INV(.5000000000000001)',2.782916424671767e-16,5e-13],
 ['NORM.S.INV(.9999999999999999)',8.209536151601387,5e-13],
 ['NORM.S.DIST(-37,TRUE)',5.725571222524577e-300,5e-12],
 ['NORM.S.DIST(-30,TRUE)',4.906713927148187e-198,5e-12],
 ['NORM.S.DIST(-15,TRUE)',3.670966199312751e-51,5e-12],
 ['NORM.S.DIST(-8,TRUE)',6.220960574271784e-16,5e-12],
 ['NORM.S.DIST(.1,TRUE)',.539827837277029,5e-12],
 ['NORM.S.DIST(3,TRUE)',.9986501019683699,5e-12],
 ['NORM.S.DIST(12,TRUE)',1,5e-12],
 ['ERFC.PRECISE(8)',1.1224297172982926e-29,5e-12],
 ['ERFC.PRECISE(20)',5.395865611607901e-176,5e-12],
 ['ERFC.PRECISE(27)',5.23705e-319,5e-12,5e-324],
 ['ERF(8,9)',1.1224296759279753e-29,5e-11],
 ['ERF(20,20.001)',2.118386585514173e-177,5e-11],
 ['ERF(-9,-8)',1.1224296759279753e-29,5e-11],
 ['ERF(1,1.000000000001)',4.1514440071843433e-13,5e-11],
 ['CONFIDENCE.NORM(1e-80,2,25)',7.611199358238403,5e-12],
 ['CONFIDENCE.NORM(1e-40,2,25)',5.345042654443501,5e-12],
 ['CONFIDENCE.NORM(1e-20,2,25)',3.7344179396936243,5e-12],
 ['CONFIDENCE.NORM(.05,2,25)',.7839855938160218,5e-12],
 ['BETA.INV(1e-14,2,3)',4.082483015749751e-8,2e-9],
 ['BETA.INV(1e-80,2,3)',4.08248290463863e-41,2e-9],
 ['BETA.INV(1e-50,.25,3)',2.5571126352690137e-201,2e-9],
 ['BETA.INV(.9999999999999999,5,2)',.9999999972794326,2e-9],
 ['BETA.INV(1e-60,100,20)',.15742293006171362,2e-9],
 ['GAMMA.INV(1e-60,.5,2)',1.570796326794958e-120,2e-9],
 ['GAMMA.INV(1e-25,.1,1)',6.073048362408394e-251,2e-9],
 ['GAMMA.INV(1e-80,3,2)',7.829735282337704e-27,2e-9],
 ['GAMMA.INV(.9999999999999999,100,2)',410.8876909906093,2e-9],
 ['GAMMA.INV(1e-25,2,1)',4.472135955000252e-13,2e-9],
 ['CHISQ.INV.RT(1e-80,5)',383.6294586050746,2e-9],
 ['CHISQ.INV.RT(1e-40,1)',178.55925611137764,2e-9],
 ['CHISQ.INV.RT(1e-30,100)',358.0294606001977,2e-9],
 ['T.INV.2T(1e-40,1)',6.366197723675814e39,2e-9],
 ['T.INV.2T(1e-30,3)',13016380892.071493,2e-9],
 ['T.INV.2T(1e-50,9)',927748.1400869524,2e-9],
 ['T.INV.2T(1e-90,1)',6.366197723675813e89,2e-9],
 ['T.DIST.RT(1e200,1)',3.1830988618379067e-201,3e-9],
 ['T.DIST.RT(1e100,3)',1.1026577908435841e-300,3e-9],
 ['T.DIST.RT(1e20,9)',2.545897037107018e-177,3e-9],
 ['T.DIST.RT(1e308,1)',3.183098861837906e-309,3e-9,5e-324],
 ['T.DIST.RT(20,100)',4.997133930668478e-37,3e-9],
 ['F.DIST.RT(1e308,20000,1)',7.97874587308194e-155,4e-9],
 ['F.DIST.RT(1e8,5,11)',1.0066988222426143e-41,4e-9],
 ['F.DIST.RT(1e300,1,1)',6.366197723675813e-151,4e-9],
 ['F.DIST(1e-100,3,10,TRUE)',1.4827020794964068e-150,4e-9],
 ['F.INV.RT(1e-80,5,11)',1234344242039183,3e-9],
 ['F.INV.RT(1e-80,1,1)',4.052847345693511e159,3e-9],
 ['F.INV.RT(1e-30,10,5)',1766477659653.63,3e-9],
 ['BINOM.INV(1,.5,.5)',0,0],
 ['BINOM.INV(1,.5,.5000000000000001)',1,0],
 ['BINOM.INV(100,.5,1e-20)',7,0],
 ['BINOM.INV(100,.5,.9999999999999999)',89,0],
 ['BINOM.INV(30,.1,1e-12)',0,0],
 ['BINOM.INV(20,.25,.9999999999999999)',20,0],
 ['BINOM.INV(128,.5,1e-30)',6,0],
 ['BINOM.INV(64,.5,.5)',32,0],
 ['BINOM.INV(1000,.5,1e-30)',321,0],
 ['BINOM.INV(2000,.2,1e-20)',244,0],
 ['BINOM.INV(10000,.6,.9999999999999999)',6400,0],
 ['BINOM.DIST(4000,10000,.4,FALSE)',.008143160306594536,2e-10],
 ['BINOM.DIST(4000,10000,.4,TRUE)',.5043429963115055,2e-10],
 ['BINOM.DIST(100,1000,.5,FALSE)',5.958935980362969e-162,2e-10],
 ['BINOM.DIST(100,1000,.5,TRUE)',6.701717790006182e-162,2e-10],
 ['BINOM.DIST(0,10000,.001,FALSE)',4.517334597704861e-5,2e-10],
 ['BINOM.DIST(0,10000,.001,TRUE)',4.517334597704865e-5,2e-10],
 ['BINOM.DIST(2999,3000,.9,FALSE)',1.7799469687646574e-135,2e-10],
 ['BINOM.DIST(2999,3000,.9,TRUE)',1,2e-10]
];
const n=(value:number):CellValue=>({kind:'number',value}),fx=(source:string):CellValue=>({kind:'formula',source});
const near=(value:CellValue|undefined,want:number,label:string,rel=3e-9,abs=0)=>{
 assert.equal(value?.kind,'number',label+' '+JSON.stringify(value));
 if(value?.kind==='number')assert.ok(Math.abs(value.value-want)<=Math.max(abs,Math.abs(want)*rel),label+': '+value.value+' != '+want);
};
const array=(xs:readonly number[])=>'{'+xs.join(';')+'}';
test('M53 74 independent tail, quantile, confidence and binomial-jump references',()=>{
 const d=createDocument('sheets','m53-tail-oracle'),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 for(const [f,v,rel,abs]of oracle)near(r.evaluate(id,'='+f).value,v,f,rel,abs);
 assert.equal(oracle.length,74);
 near(r.evaluate(id,'=BINOM.INV(9999,.5,.5)').value,4999,'symmetric exact median',0);
 assert.equal(r.evaluate(id,'=BETA.INV(1e-110,2,3)').state,'unsupported');
 assert.deepEqual(r.evaluate(id,'=T.INV(0,5)').value,{kind:'error',value:'#NUM!'});
});
test('M53 scale-invariant paired/Welch/pooled t, F and Z tests; exact differences of sample means',()=>{
 const d=createDocument('sheets','m53-scaled-tests'),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 for(const e of [-600,600]){
  const a=array([6,7,9,15,21].map(v=>v*2**e)),b=array([20,28,31,38,40].map(v=>v*2**e));
  for(const [kind,p]of [[1,.00024133958617302193],[2,.002515477478067663],[3,.002866267025450931]]){
   const f='=T.TEST('+a+','+b+',2,'+kind+')';near(r.evaluate(id,f).value,p!,f);
  }
  near(r.evaluate(id,'=F.TEST('+a+','+b+')').value,.6483178467861745,'scale F '+e);
  near(r.evaluate(id,'=Z.TEST('+a+','+(4*2**e)+')').value,.0035326719214968,'scale Z '+e);
 }
 const base=2**53;
 near(r.evaluate(id,'=T.TEST('+array([base,base+2,base+2])+','+array([base,base,base+2])+',2,3)').value,.5185185185185185,'sub-ULP mean difference');
 const a=array([1.5,1.8,1.6,1.4].map(v=>v*2**1023)),b=array([-1.5,-1.2,-1.8,-1.4].map(v=>v*2**1023));
 near(r.evaluate(id,'=T.TEST('+a+','+b+',2,1)').value,.00015391291213527944,'overflowing pair differences');
 near(r.evaluate(id,'=CHISQ.TEST({1e200;1e200},{2e200;2e200})').value,0,'overflowing chi intermediate',0);
});
test('M53 centered multivariable regression and stable matrix multiplication preserve native formulas and spills',()=>{
 const d=createDocument('sheets','m53-centered-regression'),s=d.sheets[0]!,id=s.id;
 const x=[0,1,2,3,4,5],z=[0,1,1,0,2,3],y=[4,8,10,10,17,22],offset=2**52,offset2=2**51;
 for(let i=0;i<y.length;i++){
  s.cells[(i+1)+':1']={value:n(y[i]!)};s.cells[(i+1)+':2']={value:n(offset+x[i]!)};
  s.cells[(i+1)+':3']={value:n(offset2+z[i]!)};
 }
 s.cells['1:5']={value:n(offset+6)};s.cells['1:6']={value:n(offset2+4)};
 s.cells['2:5']={value:n(offset+7)};s.cells['2:6']={value:n(offset2+2)};
 s.cells['1:8']={value:fx('=TREND(A1:A6,B1:C6,E1:F2)')};
 s.cells['4:8']={value:fx('=LINEST(A1:A6,B1:C6,TRUE,TRUE)')};
 s.cells['11:8']={value:fx('=MMULT({1e16,1,-1e16},{1;1;1})')};
 const calc=new WorkbookCalculator(),r=calc.calculate(d);
 // Independent M52 NumPy regression fixture translated by exact offsets.
 near(r.get(id,1,8).value,26.362676056338028,'centered prediction 1');
 near(r.get(id,2,8).value,23.5,'centered prediction 2');
 near(r.get(id,4,8).value,2.4964788732394365,'slope 2');
 near(r.get(id,4,9).value,2.130281690140845,'slope 1');
 near(r.get(id,6,8).value,.9980312572380249,'r squared');
 near(r.get(id,6,9).value,.3737263189853603,'residual SE');
 near(r.get(id,8,9).value,.4190140845070418,'residual SS');
 near(r.get(id,11,8).value,1,'matrix sum',0);
 near(r.evaluate(id,'=TREND({1;-1;0},{1e308;-1e308;0},5e307)').value,.5,'extreme finite prediction');
 assert.equal(r.evaluate(id,'=LINEST({1;2;3},{1,1;2,2;3,3})').state,'unsupported');
 const bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId),cache=new Map(o.cachedValues),sid=o.document.sheets[0]!.id;
 near(cache.get(sid+'!1:8'),26.362676056338028,'native cached trend');
 near(cache.get(sid+'!2:8'),23.5,'native spill cache');
 near(cache.get(sid+'!11:8'),1,'native MMULT cache',0);
 assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 const next=structuredClone(d);next.sheets[0]!.cells['1:5']={value:n(offset+7)};next.sheets[0]!.cells['1:6']={value:n(offset2+2)};
 near(calc.calculate(next).get(id,1,8).value,23.5,'edited trend');
 const p=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,1)));
 const q=applyCalculationUpdate(p,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(p,next,2)));
 near(new WorkbookCalculator().calculate(q.document).get(id,1,8).value,23.5,'worker trend');
 const legacy=createDocument('sheets','m53-stat-legacy');legacy.sheets[0]!.cells['1:1']={value:fx('=TINV(1e-40,1)')};legacy.sheets[0]!.cells['2:1']={value:fx('=CRITBINOM(100,.5,1e-20)')};
 const old=openLegacyXls(writeLegacyXls(legacy),legacy.documentId),oc=new Map(old.cachedValues),oid=old.document.sheets[0]!.id;
 near(oc.get(oid+'!1:1'),6.366197723675814e39,'BIFF8 extreme inverse');near(oc.get(oid+'!2:1'),7,'BIFF8 binomial',0);
});

