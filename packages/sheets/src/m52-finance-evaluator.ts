// SPDX-License-Identifier: MIT
/** Regular coupon schedules use the maturity day (or month-end) as a
 * permanent anchor. No host-local date parser or currency rounding. */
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
function yieldFor(c:Coupon,rate:number,target:number,redemption:number,tick:Tick):M37Result{
 if(c.n===1){
  const payment=100*rate/c.frequency,dirty=target+payment*c.A/c.E;
  if(dirty<=0)return err('#NUM!');
  return num(((redemption+payment)/dirty-1)*c.frequency*c.E/c.DSC);
 }
 const atZero=price(c,rate,0,redemption,tick);
 if(!Number.isFinite(atZero))return unknown();
 if(Math.abs(atZero-target)<=1e-12*Math.max(1,target))return num(0);
 // Negative-yield multi-coupon profiles need a separate reference comparison.
 if(target>atZero)return unknown();
 let lo=0,hi=.1,p=price(c,rate,hi,redemption,tick);
 while(p>target&&hi<1e6){tick();hi*=2;p=price(c,rate,hi,redemption,tick);}
 if(!Number.isFinite(p)||p>target)return unknown();
 for(let k=0;k<100;k++){
  tick();const mid=lo+(hi-lo)/2;
  if(mid===lo||mid===hi)return num(mid);
  const value=price(c,rate,mid,redemption,tick);
  if(!Number.isFinite(value))return unknown();
  if(value>target)lo=mid;else hi=mid;
  if(Math.abs(value-target)<=Math.max(1,target)*1e-12)return num(mid);
 }
 return unknown();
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
export function evaluateM52Finance(name:string,args:readonly (Scalar|undefined)[],s:System,tick:Tick):M37Result{
 const firstError=args.find((v):v is Err=>v?.kind==='error');if(firstError)return firstError;
 if(name==='VDB')return depreciation(args,tick);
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
