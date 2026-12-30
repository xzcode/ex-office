// SPDX-License-Identifier: MIT
/** Regular coupon schedules use the maturity day (or month-end) as a
 * permanent anchor. No host-local date parser or currency rounding. */
import {StableSum} from './numerical-stability.js';
import {multiplyExp} from './financial-stability.js';
import type {CellValue} from '@office-ex/core';
import type {M37Result} from './m37-evaluator.js';
import {dateToSerial,serialToDate} from './formatting.js';
import {evaluateM48Scalar} from './m48-evaluator.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Err=Extract<Scalar,{kind:'error'}>;
type Unsupported={kind:'unsupported'};
type Tick=()=>void;
type System='1900'|'1904';
type DateParts={year:number;month:number;day:number};
const err=(value:Err['value']):Err=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const unknown=():Unsupported=>({kind:'unsupported'});
function numeric(v:Scalar|undefined,fallback=0):number|Err{
 if(v===undefined)return fallback;if(v.kind==='error')return v;if(v.kind==='blank')return 0;
 if(v.kind==='number')return Number.isFinite(v.value)?v.value:err('#NUM!');if(v.kind==='boolean')return Number(v.value);
 if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(v.value.trim()))return err('#VALUE!');
 const n=Number(v.value);return Number.isFinite(n)?n:err('#NUM!');
}
function logical(v:Scalar|undefined):boolean|Err{
 if(v?.kind==='string'){if(/^true$/i.test(v.value))return true;if(/^false$/i.test(v.value))return false;return err('#VALUE!');}
 const n=numeric(v);return typeof n==='number'?n!==0:n;
}
const leap=(y:number)=>y%4===0&&(y%100!==0||y%400===0);
const monthDays=(y:number,m:number)=>m===2?leap(y)?29:28:[4,6,9,11].includes(m)?30:31;
function date(v:Scalar|undefined,s:System):number|Err|Unsupported{
 if(v?.kind==='string')return unknown();
 const n=numeric(v);if(typeof n!=='number')return n;
 const last=s==='1900'?2958465:2957003;
 if(n<0||n>=last+1)return err('#VALUE!');
 if(s==='1900'&&n<367)return unknown();
 return Math.trunc(n);
}
function febEnd(x:DateParts){return x.month===2&&x.day===monthDays(x.year,x.month);}
function dayCount(a:number,b:number,basis:number,s:System):number|Unsupported{
 if(basis!==0&&basis!==4)return b-a;
 const x=serialToDate(a,s),y=serialToDate(b,s);
 // The US February month-end convention differs between DAYS360 and
 // several coupon functions. Admit the ordinary non-February-end profile.
 if(basis===0&&(febEnd(x)||febEnd(y)))return unknown();
 let d1=x.day,d2=y.day;
 if(basis===4){d1=Math.min(d1,30);d2=Math.min(d2,30);}
 else{if(d1===31)d1=30;if(d2===31&&d1>=30)d2=30;}
 return (y.year-x.year)*360+(y.month-x.month)*30+d2-d1;
}
type Coupon={previous:number;next:number;n:number;A:number;E:number;DSC:number;frequency:number;basis:number};
function coupon(settlement:number,maturity:number,frequency:number,basis:number,s:System,tick:Tick):Coupon|Err|Unsupported{
 if(settlement>=maturity||![1,2,4].includes(frequency)||basis<0||basis>4)return err('#NUM!');
 const m=serialToDate(maturity,s),step=12/frequency,eom=m.day===monthDays(m.year,m.month);
 function at(k:number):number|undefined{
  const offset=m.year*12+m.month-1-k*step,year=Math.floor(offset/12),month=offset-year*12+1;
  if(year<1||year>9999)return;
  const end=monthDays(year,month),day=eom?end:Math.min(m.day,end);
  const value=dateToSerial(year,month,day,s);
  return value>=0&&(s==='1904'||value>=367)?value:undefined;
 }
 let n=0,next=maturity,previous=maturity;
 while(previous>settlement){
  tick();if(++n>2000)return unknown();
  next=previous;const value=at(n);if(value===undefined)return unknown();previous=value;
 }
 const A=dayCount(previous,settlement,basis,s),NC=dayCount(settlement,next,basis,s);
 if(typeof A!=='number')return A;if(typeof NC!=='number')return NC;
 const E=basis===1?next-previous:basis===3?365/frequency:360/frequency;
 const DSC=basis===0||basis===4?E-A:NC;
 if(A<0||E<=0||DSC<=0)return unknown();
 // Protect inconsistent 30/360 adjustments around shortened coupon dates.
 if((basis===0||basis===4)&&Math.abs(NC-DSC)>1e-9)return unknown();
 return {previous,next,n,A,E,DSC,frequency,basis};
}
function price(c:Coupon,rate:number,yieldRate:number,redemption:number,tick:Tick):number{
 const payment=100*rate/c.frequency,accrued=payment*c.A/c.E,remaining=c.DSC/c.E;
 if(c.n===1)return (redemption+payment)/(1+yieldRate/c.frequency*remaining)-accrued;
 const log=Math.log1p(yieldRate/c.frequency);
 let sum=0,comp=0;
 for(let i=0;i<c.n;i++){
  tick();const term=(payment+(i===c.n-1?redemption:0))*Math.exp(-(remaining+i)*log)-comp;
  const next=sum+term;comp=(next-sum)-term;sum=next;
 }
 return sum-accrued;
}
// A monotonic nonnegative coupon yield must be bracketed. Stop on a
// representable interval, not a price-relative residual that can erase a
// legitimate small yield. Preserve the existing negative-yield boundary.
function solveCouponYield(residual:(y:number)=>number,tick:Tick):M37Result{
 const zero=residual(0);if(!Number.isFinite(zero)||zero<0)return unknown();if(zero===0)return num(0);
 let lo=0,hi=.1,p=residual(hi);
 while(p>0&&hi<1e6){tick();hi*=2;p=residual(hi);}
 if(!Number.isFinite(p)||p>0)return unknown();if(p===0)return num(hi);
 for(let k=0;k<192;k++){
  tick();const mid=lo+(hi-lo)/2;
  if(mid===lo||mid===hi||hi-lo<=4*Number.EPSILON*hi)return num(mid);
  const value=residual(mid);if(!Number.isFinite(value))return unknown();if(value===0)return num(mid);
  if(value>0)lo=mid;else hi=mid;
 }
 return unknown();
}
function discountedCoupon(sum:StableSum,flow:number,exponent:number):void{
 if(Math.abs(exponent)<.5){sum.add(flow);sum.add(flow*Math.expm1(exponent));}
 else sum.add(multiplyExp(flow,exponent));
}
function yieldFor(c:Coupon,rate:number,target:number,redemption:number,tick:Tick):M37Result{
 const payment=100*rate/c.frequency,accrued=payment*c.A/c.E,remaining=c.DSC/c.E;
 const atZero=price(c,rate,0,redemption,tick);
 if(!Number.isFinite(atZero))return unknown();if(target===atZero)return num(0);
 if(c.n===1){
  const dirty=target+accrued;if(dirty<=0)return err('#NUM!');
  const residual=new StableSum();for(const v of [redemption,payment,-target,-accrued])residual.add(v);
  return num(residual.value/dirty*c.frequency/remaining);
 }
 if(target>atZero)return unknown();
 return solveCouponYield(y=>{
  const log=Math.log1p(y/c.frequency),sum=new StableSum();sum.add(-target);sum.add(-accrued);
  for(let i=0;i<c.n;i++){
   tick();const exponent=-(remaining+i)*log;discountedCoupon(sum,payment,exponent);
   if(i===c.n-1)discountedCoupon(sum,redemption,exponent);
  }
  return sum.value;
 },tick);
}
function duration(c:Coupon,rate:number,yieldRate:number,tick:Tick):number{
 const payment=100*rate/c.frequency,log=Math.log1p(yieldRate/c.frequency);
 const remaining=c.DSC/c.E;
 // Factor out the discount of the first cash flow so late maturities
 // cannot turn the weighted quotient into 0/0 merely by underflow.
 let pv=0,weighted=0;
 for(let i=0;i<c.n;i++){
  tick();const flow=(payment+(i===c.n-1?100:0))*Math.exp(-i*log);
  pv+=flow;weighted+=flow*(remaining+i)/c.frequency;
 }
 return weighted/pv;
}
function interestAtMaturity(name:string,args:readonly (Scalar|undefined)[],s:System,tick:Tick):M37Result{
 const accrual=name==='ACCRINTM';
 const first=date(args[0],s),second=date(args[1],s);
 if(typeof first!=='number')return first;if(typeof second!=='number')return second;
 const issue=accrual?first:date(args[2],s);if(typeof issue!=='number')return issue;
 const rate=numeric(args[accrual?2:3]);if(typeof rate!=='number')return rate;
 const quote=numeric(args[accrual?3:4],accrual?1000:0);if(typeof quote!=='number')return quote;
 const raw=numeric(args[accrual?4:5]);if(typeof raw!=='number')return raw;
 const basis=Math.trunc(raw);
 if(first>=second||issue>first||basis<0||basis>4||rate<0||accrual&&rate===0||quote<0||name!=='PRICEMAT'&&quote===0)return err('#NUM!');
 if(accrual){
  const fraction=evaluateM48Scalar('YEARFRAC',[num(first),num(second),num(basis)],s,tick);
  return fraction.kind==='number'?num(quote*rate*fraction.value):fraction;
 }
 const dim=dayCount(issue,second,basis,s),a=dayCount(issue,first,basis,s),dsm=dayCount(first,second,basis,s);
 if(typeof dim!=='number')return dim;if(typeof a!=='number')return a;if(typeof dsm!=='number')return dsm;
 if(dsm<=0)return unknown();
 let B=basis===3?365:360;
 if(basis===1){
  const i=serialToDate(issue,s),m=serialToDate(second,s);
  if(i.year!==m.year)return unknown();B=leap(i.year)?366:365;
 }
 const total=100*(1+rate*dim/B),accrued=100*rate*a/B;
 if(name==='PRICEMAT')return num(total/(1+quote*dsm/B)-accrued);
 const dirty=quote+accrued;if(dirty<=0)return err('#NUM!');
 return num((total/dirty-1)*B/dsm);
}
function depreciation(args:readonly (Scalar|undefined)[],tick:Tick):M37Result{
 const v:number[]=[];
 for(let i=0;i<6;i++){const n=numeric(args[i],i===5?2:0);if(typeof n!=='number')return n;v.push(n);}
 const flag=logical(args[6]);if(typeof flag!=='boolean')return flag;
 const [cost,salvage,life,start,end,factor]=v as [number,number,number,number,number,number];
 if(cost<0||salvage<0||life<=0||start<0||end<start||end>life||factor<=0)return err('#NUM!');
 if(salvage>=cost||start===end)return num(0);
 if(!Number.isInteger(life)||life>100000)return unknown();
 if(!flag&&!Number.isInteger(start))return unknown();
 let balance=cost,sum=0,switched=false;
 for(let k=0;k<Math.ceil(end);k++){
  tick();const remaining=Math.max(0,balance-salvage);
  const declining=Math.min(remaining,balance*factor/life),straight=remaining/(life-k);
  if(!flag&&straight>declining)switched=true;
  const amount=switched?straight:declining;
  const overlap=Math.max(0,Math.min(end,k+1)-Math.max(start,k));
  sum+=amount*overlap;balance-=amount;
  if(balance<=salvage)break;
 }
 return num(sum);
}
// A permanent anchor prevents cumulative day drift when a month is short.
function quasiDate(anchor:number,offset:number,frequency:number,s:System):number|undefined{
 const a=serialToDate(anchor,s),monthIndex=a.year*12+a.month-1+offset*12/frequency;
 const year=Math.floor(monthIndex/12),month=monthIndex-year*12+1;
 if(year<1||year>9999)return;
 const last=monthDays(year,month),day=a.day===monthDays(a.year,a.month)?last:Math.min(a.day,last);
 const serial=dateToSerial(year,month,day,s);
 return serial>=(s==='1900'?367:0)?serial:undefined;
}
/** Sum partial coupon periods, each with its own denominator. */
function quasiFraction(start:number,end:number,anchor:number,frequency:number,basis:number,s:System,tick:Tick):number|Unsupported{
 if(start===end)return 0;
 if(start>end)return unknown();
 let k=0,left=anchor,right=quasiDate(anchor,1,frequency,s),steps=0;
 if(right===undefined)return unknown();
 while(left>start){
  tick();if(++steps>2000)return unknown();
  right=left;const previous=quasiDate(anchor,--k,frequency,s);if(previous===undefined)return unknown();left=previous;
 }
 while(right<=start){
  tick();if(++steps>2000)return unknown();
  left=right;const next=quasiDate(anchor,++k+1,frequency,s);if(next===undefined)return unknown();right=next;
 }
 let sum=0;
 while(left<end){
  tick();if(++steps>2000)return unknown();
  const from=Math.max(left,start),to=Math.min(right,end);
  const days=dayCount(from,to,basis,s);if(typeof days!=='number')return days;
  const nominal=basis===1?right-left:basis===3?365/frequency:360/frequency;
  if(days<0||nominal<=0)return unknown();
  if(basis===0||basis===4){
   const entire=dayCount(left,right,basis,s);
   if(typeof entire!=='number'||Math.abs(entire-nominal)>1e-9||days>nominal)return unknown();
  }
  sum+=days/nominal;
  if(right>=end)break;
  left=right;const next=quasiDate(anchor,++k+1,frequency,s);if(next===undefined)return unknown();right=next;
 }
 return sum;
}
function accruedPeriodic(args:readonly (Scalar|undefined)[],s:System,tick:Tick):M37Result{
 const issue=date(args[0],s),first=date(args[1],s),settlement=date(args[2],s);
 if(typeof issue!=='number')return issue;if(typeof first!=='number')return first;if(typeof settlement!=='number')return settlement;
 const rate=numeric(args[3]),par=numeric(args[4],1000),freq=numeric(args[5]),rawBasis=numeric(args[6]);
 if(typeof rate!=='number')return rate;if(typeof par!=='number')return par;if(typeof freq!=='number')return freq;if(typeof rawBasis!=='number')return rawBasis;
 const method=args[7]===undefined?true:logical(args[7]);if(typeof method!=='boolean')return method;
 const f=Math.trunc(freq),basis=Math.trunc(rawBasis);
 if(issue>=settlement||first<=issue||rate<=0||par<=0||![1,2,4].includes(f)||basis<0||basis>4)return err('#NUM!');
 const start=!method&&settlement>first?first:issue;
 const fraction=quasiFraction(start,settlement,first,f,basis,s,tick);
 return typeof fraction==='number'?num(par*rate/f*fraction):fraction;
}
function amor(name:string,args:readonly (Scalar|undefined)[],s:System,tick:Tick):M37Result{
 const purchase=date(args[1],s),first=date(args[2],s);
 if(typeof purchase!=='number')return purchase;if(typeof first!=='number')return first;
 const values:number[]=[];
 for(const i of [0,3,4,5,6]){const v=numeric(args[i]);if(typeof v!=='number')return v;values.push(v);}
 const [cost,salvage,rawPeriod,rate,b]=values as [number,number,number,number,number];
 const period=Math.trunc(rawPeriod),basis=Math.trunc(b);
 if(cost<0||salvage<0||salvage>cost||rawPeriod<0||rate<=0||rate>1||purchase>first||![0,1,3,4].includes(basis))return err('#NUM!');
 if(period>10000)return unknown();
 // A single ordinary accounting period. Actual basis uses the year
 // of purchase; ambiguous multi-year first periods remain protected.
 const a=serialToDate(purchase,s),z=serialToDate(first,s);
 if(a.year!==z.year)return unknown();
 const days=dayCount(purchase,first,basis,s);if(typeof days!=='number')return days;
 const year=basis===1?leap(a.year)?366:365:basis===3?365:360;
 const fraction=days/year;if(fraction<0||fraction>1)return unknown();
 const depreciable=cost-salvage;
 if(name==='AMORLINC'){
  const full=cost*rate,initial=Math.min(depreciable,full*fraction);
  return num(period===0?initial:Math.max(0,Math.min(full,depreciable-initial-(period-1)*full)));
 }
 // Deprecated French declining-balance profile. The published coefficient
 // table and ordinary rounded periods are admitted; terminal switch rules
 // require a separate reference Excel capture and are not guessed.
 const life=1/rate;
 if(life<3||life>4&&life<5)return err('#NUM!');
 const coefficient=life<=4?1.5:life<=6?2:2.5,adjusted=rate*coefficient;
 let balance=cost,remaining=depreciable;
 const initial=Math.round(balance*adjusted*fraction);
 if(initial>remaining)return unknown();
 if(period===0)return num(initial);
 if(period>=Math.ceil(life)-1)return unknown();
 balance-=initial;remaining-=initial;
 for(let i=1;i<=period;i++){
  tick();const amount=Math.round(balance*adjusted);
  if(amount>remaining||amount<0)return unknown();
  if(i===period)return num(amount);balance-=amount;remaining-=amount;
 }
 return unknown();
}
function oddSecurity(name:string,args:readonly (Scalar|undefined)[],s:System,tick:Tick):M37Result{
 const first=name.startsWith('ODDF'),isYield=name.endsWith('YIELD');
 const settlement=date(args[0],s),maturity=date(args[1],s),anchor=date(args[2],s),firstCoupon=first?date(args[3],s):undefined;
 if(typeof settlement!=='number')return settlement;if(typeof maturity!=='number')return maturity;if(typeof anchor!=='number')return anchor;
 if(firstCoupon!==undefined&&typeof firstCoupon!=='number')return firstCoupon;
 const offset=first?4:3,values:number[]=[];
 for(let i=offset;i<offset+5;i++){const v=numeric(args[i]);if(typeof v!=='number')return v;values.push(v);}
 const [rate,quote,redemption,frequency,rawBasis]=values as [number,number,number,number,number],f=Math.trunc(frequency),basis=Math.trunc(rawBasis);
 if(!(anchor<settlement&&settlement<maturity)||first&&!(settlement<firstCoupon!&&firstCoupon!<maturity)||rate<0||quote<0||isYield&&quote===0||redemption<=0||![1,2,4].includes(f)||basis<0||basis>4)return err('#NUM!');
 // For irregular periods, actual/360 and actual/365 need independent
 // Excel reference comparisons distinct from ordinary coupon profiles.
 if(basis===2||basis===3)return unknown();
 const payment=100*rate/f;
 if(!first){
  const total=quasiFraction(anchor,maturity,anchor,f,basis,s,tick),accrued=quasiFraction(anchor,settlement,anchor,f,basis,s,tick),remaining=quasiFraction(settlement,maturity,anchor,f,basis,s,tick);
  if(typeof total!=='number')return total;if(typeof accrued!=='number')return accrued;if(typeof remaining!=='number')return remaining;
  if(remaining<=0||Math.abs(total-accrued-remaining)>1e-9)return unknown();
  const flow=redemption+payment*total,interest=payment*accrued;
  if(!isYield)return num(flow/(1+quote/f*remaining)-interest);
  const dirty=quote+interest;if(dirty<=0)return err('#NUM!');
  const residual=new StableSum();for(const v of [redemption,payment*total,-quote,-interest])residual.add(v);
  return num(residual.value/dirty*f/remaining);
 }
 const fc=firstCoupon!,regular=coupon(fc,maturity,f,basis,s,tick);
 if('kind'in regular)return regular;
 if(regular.previous!==fc)return unknown();
 const total=quasiFraction(anchor,fc,fc,f,basis,s,tick),accrued=quasiFraction(anchor,settlement,fc,f,basis,s,tick),remaining=quasiFraction(settlement,fc,fc,f,basis,s,tick);
 if(typeof total!=='number')return total;if(typeof accrued!=='number')return accrued;if(typeof remaining!=='number')return remaining;
 if(remaining<=0||Math.abs(total-accrued-remaining)>1e-9)return unknown();
 const fn=(y:number)=>{
  const log=Math.log1p(y/f);let sum=payment*total*Math.exp(-remaining*log),correction=0;
  for(let i=1;i<=regular.n;i++){
   tick();const term=(payment+(i===regular.n?redemption:0))*Math.exp(-(remaining+i)*log)-correction;
   const next=sum+term;correction=(next-sum)-term;sum=next;
  }
  return sum-payment*accrued;
 };
 if(!isYield)return num(fn(quote));
 const zero=fn(0);if(!Number.isFinite(zero)||quote>zero)return unknown();if(quote===zero)return num(0);
 return solveCouponYield(y=>{
  const log=Math.log1p(y/f),sum=new StableSum();sum.add(-quote);sum.add(-payment*accrued);
  discountedCoupon(sum,payment*total,-remaining*log);
  for(let i=1;i<=regular.n;i++){tick();const exponent=-(remaining+i)*log;discountedCoupon(sum,payment,exponent);if(i===regular.n)discountedCoupon(sum,redemption,exponent);}
  return sum.value;
 },tick);
}
export function evaluateM52Finance(name:string,args:readonly (Scalar|undefined)[],s:System,tick:Tick):M37Result{
 const firstError=args.find((v):v is Err=>v?.kind==='error');if(firstError)return firstError;
 if(name==='VDB')return depreciation(args,tick);
 if(name==='ACCRINT')return accruedPeriodic(args,s,tick);
 if(name==='AMORLINC'||name==='AMORDEGRC')return amor(name,args,s,tick);
 if(name.startsWith('ODDF')||name.startsWith('ODDL'))return oddSecurity(name,args,s,tick);
 if(name==='ACCRINTM'||name==='PRICEMAT'||name==='YIELDMAT')return interestAtMaturity(name,args,s,tick);
 const first=date(args[0],s),second=date(args[1],s);
 if(typeof first!=='number')return first;if(typeof second!=='number')return second;
 const isCoupon=name.startsWith('COUP'),isDuration=name==='DURATION'||name==='MDURATION';
 const at=isCoupon?2:isDuration?4:5;
 const f=numeric(args[at]),b=numeric(args[at+1]);if(typeof f!=='number')return f;if(typeof b!=='number')return b;
 const c=coupon(first,second,Math.trunc(f),Math.trunc(b),s,tick);
 if('kind'in c)return c;
 if(isCoupon){switch(name){
  case 'COUPDAYBS':return num(c.A);case 'COUPDAYS':return num(c.E);case 'COUPDAYSNC':return num(c.DSC);
  case 'COUPNCD':return num(c.next);case 'COUPPCD':return num(c.previous);case 'COUPNUM':return num(c.n);default:return unknown();
 }}
 const rate=numeric(args[2]),quote=numeric(args[3]),redemption=isDuration?100:numeric(args[4]);
 if(typeof rate!=='number')return rate;if(typeof quote!=='number')return quote;if(typeof redemption!=='number')return redemption;
 if(rate<0||quote<0||redemption<=0||name==='YIELD'&&quote===0)return err('#NUM!');
 if(name==='PRICE')return num(price(c,rate,quote,redemption,tick));
 if(name==='YIELD')return yieldFor(c,rate,quote,redemption,tick);
 const d=duration(c,rate,quote,tick);
 return Number.isFinite(d)?num(name==='MDURATION'?d/(1+quote/c.frequency):d):unknown();
}
