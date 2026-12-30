// SPDX-License-Identifier: MIT
/** Original, deterministic M37 calculation kernels. No external office engine.
 * Integer/binary64 profiles and work are bounded; unverified cases stay uncomputed. */
import {StableMoments,StablePairedMoments,StableSum,interpolate} from './numerical-stability.js';
import type {CellValue} from '@office-ex/core';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type ErrorValue=Extract<Scalar,{kind:'error'}>;
type Unsupported={kind:'unsupported'};
export type M37Result=Scalar|Unsupported;
export type M37Input={value:Scalar|undefined;reference:boolean}|{values:readonly Scalar[];reference:true};
type Tick=()=>void;
type System='1900'|'1904';
const err=(value:ErrorValue['value']):ErrorValue=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const str=(value:string):Scalar=>({kind:'string',value});
const unsupported=():Unsupported=>({kind:'unsupported'});
function numeric(v:Scalar|undefined,fallback=0):number|ErrorValue{
 if(v===undefined)return fallback;
 if(v.kind==='blank')return 0;
 if(v.kind==='number')return Number.isFinite(v.value)?v.value:err('#NUM!');
 if(v.kind==='error')return v;
 if(v.kind==='boolean')return Number(v.value);
 const t=v.value.trim();if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(t))return err('#VALUE!');
 const n=Number(t);return Number.isFinite(n)?n:err('#NUM!');
}
const mod=(n:number,d:number)=>((n%d)+d)%d;
const weekday=(s:number,system:System)=>mod(s+(system==='1904'?5:6),7);
const lastDate=(system:System)=>system==='1904'?2957003:2958465;
// Gregorian calendar logic after the fictitious 1900 leap day. Older dates
// deliberately require separate Excel-oracle verification.
const minDate=(system:System)=>system==='1904'?0:367;
const origin=(system:System)=>system==='1904'?Date.UTC(1904,0,1):Date.UTC(1899,11,31);
const DAY=86400000;
function dateInput(v:Scalar|undefined,system:System):number|ErrorValue|Unsupported{
 if(v?.kind==='string')return unsupported();
 const n=numeric(v);if(typeof n!=='number')return n;
 if(n<0||n>=lastDate(system)+1)return err('#NUM!');
 const day=Math.floor(n);return day<minDate(system)?unsupported():day;
}
function weekNumber(day:number,type:number,system:System):M37Result{
 if(![1,2,11,12,13,14,15,16,17,21].includes(type))return err('#NUM!');
 const date=new Date(origin(system)+(day-(system==='1900'?1:0))*DAY);
 const year=date.getUTCFullYear();
 if(type===21){
  const thursday=new Date(date.getTime()+(3-mod(date.getUTCDay()+6,7))*DAY);
  return num(1+Math.floor((thursday.getTime()-Date.UTC(thursday.getUTCFullYear(),0,1))/DAY/7));
 }
 const start=type===1||type===17?0:type===2?1:type-10;
 const jan=new Date(Date.UTC(year,0,1));
 return num(1+Math.floor(((date.getTime()-jan.getTime())/DAY+mod(jan.getUTCDay()-start,7))/7));
}
const bases:Readonly<Record<string,number>>={BIN:2,OCT:8,HEX:16};
function baseConvert(name:string,args:readonly (Scalar|undefined)[]):M37Result{
 const [src,dst]=name.split('2');if(!src||!dst)return unsupported();
 let n:number;
 if(src==='DEC'){
  const v=numeric(args[0]);if(typeof v!=='number')return v;n=Math.trunc(v);
  if(!Number.isSafeInteger(n))return err('#NUM!');
 }else{
  const v=args[0];if(v?.kind==='error')return v;
  const text=v?.kind==='number'||v?.kind==='string'?String(v.value).toUpperCase():'';
  const valid=src==='BIN'?/^[01]{1,10}$/:src==='OCT'?/^[0-7]{1,10}$/:/^[0-9A-F]{1,10}$/;
  if(!valid.test(text))return err('#NUM!');
  const base=bases[src]!;n=parseInt(text,base);const width=base**10;
  if(text.length===10&&n>=width/2)n-=width;
 }
 if(dst==='DEC')return num(n);
 const base=bases[dst]!,width=base**10;if(n< -width/2||n>=width/2)return err('#NUM!');
 let places:number|undefined;
 if(args[1]!==undefined){
  const v=numeric(args[1]);if(typeof v!=='number')return v;
  places=Math.trunc(v);if(places<1||places>10)return err('#NUM!');
 }
 if(n<0)return str((n+width).toString(base).toUpperCase().padStart(10,'0'));
 const value=n.toString(base).toUpperCase();
 return places===undefined?str(value):places<value.length?err('#NUM!'):str(value.padStart(places,'0'));
}
function annuity(r:number,n:number):{growth:number;factor:number}{
 if(r===0)return{growth:1,factor:n};
 const log=n*Math.log1p(r);return{growth:Math.exp(log),factor:Math.expm1(log)/r};
}
function payment(r:number,n:number,pv:number,fv:number,type:number):number{
 const {growth,factor}=annuity(r,n);
 return -(pv*growth+fv)/(factor*(1+r*type));
}
const finance=new Set(['PMT','PV','FV','NPER','IPMT','PPMT','SLN','SYD','EFFECT','NOMINAL']);
export function evaluateM37Scalar(name:string,args:readonly (Scalar|undefined)[],system:System,tick:Tick):M37Result{
 const firstError=args.find((v):v is ErrorValue=>v?.kind==='error');if(firstError)return firstError;
 if(/^(?:DEC|BIN|OCT|HEX)2(?:DEC|BIN|OCT|HEX)$/.test(name))return baseConvert(name,args);
 if(name==='WEEKNUM'||name==='ISOWEEKNUM'){
  const day=dateInput(args[0],system);if(typeof day!=='number')return day;
  const type=name==='ISOWEEKNUM'?21:numeric(args[1],1);if(typeof type!=='number')return type;
  return weekNumber(day,Math.trunc(type),system);
 }
 const vals:number[]=[];
 for(const value of args){const n=numeric(value);if(typeof n!=='number')return n;vals.push(n);}
 const a=vals[0]??0,b=vals[1]??0,c=vals[2]??0,d=vals[3]??0,e=vals[4]??0,f=vals[5]??0;
 if(finance.has(name)){
  if(name==='SLN')return c===0?err('#DIV/0!'):c<0?err('#NUM!'):num((a-b)/c);
  if(name==='SYD')return c<=0||d<=0||d>c?err('#NUM!'):num((a-b)*(c-d+1)*2/(c*(c+1)));
  if(name==='EFFECT'||name==='NOMINAL'){
   const periods=Math.trunc(b);if(a<=0||periods<1)return err('#NUM!');
   return num(name==='EFFECT'?Math.expm1(periods*Math.log1p(a/periods)):periods*Math.expm1(Math.log1p(a)/periods));
  }
  const interest=name==='IPMT'||name==='PPMT',type=interest?f:e;
  if(a<=-1||![0,1].includes(type))return unsupported();
  if(name==='NPER'){
   if(a===0)return b===0?err('#DIV/0!'):num(-(c+d)/b);
   const adjusted=b*(1+a*type)/a,ratio=(adjusted-d)/(c+adjusted);
   return ratio>0?num(Math.log(ratio)/Math.log1p(a)):err('#NUM!');
  }
  const periods=interest?c:b;if(periods<0)return unsupported();
  if(interest){
   if(b<1||b>periods)return err('#NUM!');
   if(!Number.isInteger(b))return unsupported();
   if(periods===0)return err('#NUM!');
   const pmt=payment(a,periods,d,e,type),before=annuity(a,b-1);
   let ipmt=-(d*before.growth+pmt*(1+a*type)*before.factor)*a;
   if(type===1)ipmt=b===1?0:ipmt/(1+a);
   return num(name==='IPMT'?ipmt:pmt-ipmt);
  }
  const {growth,factor}=annuity(a,periods),adjustment=factor*(1+a*type);
  if(name==='FV')return num(-(d*growth+c*adjustment));
  if(name==='PV')return num(-(d+c*adjustment)/growth);
  return adjustment===0?err('#DIV/0!'):num(payment(a,periods,c,d,type));
 }
 if(name.startsWith('BIT')){
  const limit=2**48-1;if(!Number.isInteger(a)||a<0||a>limit||!Number.isInteger(b))return err('#NUM!');
  let result:bigint;
  if(name==='BITLSHIFT'||name==='BITRSHIFT'){
   if(Math.abs(b)>53)return err('#NUM!');
   const shift=name==='BITLSHIFT'?b:-b;
   result=shift<0?BigInt(a)>>BigInt(-shift):BigInt(a)<<BigInt(shift);
  }else{
   if(b<0||b>limit)return err('#NUM!');
   result=name==='BITAND'?BigInt(a)&BigInt(b):name==='BITOR'?BigInt(a)|BigInt(b):BigInt(a)^BigInt(b);
  }
  return result>BigInt(limit)?err('#NUM!'):num(Number(result));
 }
 switch(name){
 case 'PI':return num(Math.PI);
 case 'EXP':return num(Math.exp(a));
 case 'LN':return a<=0?err('#NUM!'):num(Math.log(a));
 case 'LOG10':return a<=0?err('#NUM!'):num(Math.log10(a));
 case 'LOG':{const base=args[1]===undefined?10:b;return a<=0||base<=0?err('#NUM!'):base===1?err('#DIV/0!'):num(Math.log(a)/Math.log(base));}
 case 'SIN':return num(Math.sin(a));
 case 'COS':return num(Math.cos(a));
 case 'TAN':return num(Math.tan(a));
 case 'ASIN':return Math.abs(a)>1?err('#NUM!'):num(Math.asin(a));
 case 'ACOS':return Math.abs(a)>1?err('#NUM!'):num(Math.acos(a));
 case 'ATAN':return num(Math.atan(a));
 case 'ATAN2':return a===0&&b===0?err('#DIV/0!'):num(Math.atan2(b,a));
 case 'SINH':return num(Math.sinh(a));
 case 'COSH':return num(Math.cosh(a));
 case 'TANH':return num(Math.tanh(a));
 case 'DEGREES':return num(a*(180/Math.PI));
 case 'RADIANS':return num(a*(Math.PI/180));
 case 'QUOTIENT':return b===0?err('#DIV/0!'):num(Math.trunc(a/b));
 case 'FACT':{
  if(a<0||a>=171)return err('#NUM!');let v=1;for(let i=2;i<=Math.trunc(a);i++){tick();v*=i;}return num(v);
 }
 case 'COMBIN':{
  if(a<0||b<0||!Number.isSafeInteger(Math.trunc(a))||Math.trunc(a)<Math.trunc(b))return err('#NUM!');
  const n=Math.trunc(a),k=Math.min(Math.trunc(b),n-Math.trunc(b));let v=1;
  for(let i=1;i<=k;i++){tick();v*=((n-k+i)/i);if(!Number.isFinite(v))return err('#NUM!');}
  return num(Math.round(v));
 }
 default:return unsupported();
 }
}
const pairNames=new Set(['CORREL','PEARSON','COVAR','COVARIANCE.P','COVARIANCE.S','RSQ','SLOPE','INTERCEPT','FORECAST','FORECAST.LINEAR']);
export function m37IsPaired(name:string):boolean{return pairNames.has(name);}
export function m37Collection(name:string,i:number):boolean{
 if(['GCD','LCM','SUMSQ','AVEDEV','DEVSQ'].includes(name))return true;
 if(name==='NPV')return i>0;
 if(name==='IRR'||name.startsWith('PERCENTILE')||name.startsWith('QUARTILE'))return i===0;
 if(name==='RANK'||name.startsWith('RANK.'))return i===1;
 if(name==='WORKDAY'||name==='NETWORKDAYS')return i===2;
 if(pairNames.has(name))return !name.startsWith('FORECAST')||i>0;
 return false;
}
function scalarInput(input:M37Input|undefined):Scalar|undefined{return input&&'value'in input?input.value:undefined;}
function gather(input:M37Input,tick:Tick):number[]|ErrorValue{
 const list='values'in input?input.values:input.value===undefined?[]:[input.value],values:number[]=[];
 for(const v of list){
  tick();if(v.kind==='error')return v;
  if(v.kind==='number'){values.push(v.value);continue;}
  if(input.reference||v.kind==='blank')continue;
  const n=numeric(v);if(typeof n!=='number')return n;values.push(n);
 }
 return values;
}
function gcd(a:number,b:number,tick:Tick):number{
 while(b!==0){tick();[a,b]=[b,a%b];}return a;
}
function businessDays(lo:number,hi:number,system:System,holidays:ReadonlySet<number>,tick:Tick):number{
 if(lo>hi)return 0;
 const days=hi-lo+1,full=Math.floor(days/7);let result=full*5;
 for(let i=0;i<days%7;i++){tick();const w=weekday(lo+i,system);if(w!==0&&w!==6)result++;}
 for(const day of holidays){tick();if(day>=lo&&day<=hi&&weekday(day,system)!==0&&weekday(day,system)!==6)result--;}
 return result;
}
function workCalendar(name:string,args:readonly M37Input[],system:System,tick:Tick):M37Result{
 const first=dateInput(scalarInput(args[0]),system);if(typeof first!=='number')return first;
 const days=name==='NETWORKDAYS'?dateInput(scalarInput(args[1]),system):numeric(scalarInput(args[1]));
 if(typeof days!=='number')return days;
 const holidays=new Set<number>();
 if(args[2]){
  const list='values'in args[2]?args[2].values:args[2].value===undefined?[]:[args[2].value];
  for(const v of list){tick();if(v.kind==='blank')continue;const day=dateInput(v,system);if(typeof day!=='number')return day;holidays.add(day);}
 }
 if(name==='NETWORKDAYS')return num(days>=first?businessDays(first,days,system,holidays,tick):-businessDays(days,first,system,holidays,tick));
 const count=Math.trunc(days);if(!count)return num(first);
 const low=minDate(system),high=lastDate(system),target=Math.abs(count);
 if(count>0){
  if(businessDays(first+1,high,system,holidays,tick)<target)return err('#NUM!');
  let lo=first+1,hi=high;
  while(lo<hi){tick();const mid=Math.floor((lo+hi)/2);if(businessDays(first+1,mid,system,holidays,tick)>=target)hi=mid;else lo=mid+1;}
  return num(lo);
 }
 if(businessDays(low,first-1,system,holidays,tick)<target)return err('#NUM!');
 let lo=low,hi=first-1;
 while(lo<hi){tick();const mid=Math.ceil((lo+hi)/2);if(businessDays(mid,first-1,system,holidays,tick)>=target)lo=mid;else hi=mid-1;}
 return num(lo);
}
function paired(name:string,args:readonly M37Input[],tick:Tick):M37Result{
 const forecast=name.startsWith('FORECAST'),i=forecast?1:0;
 const left=args[i]!,right=args[i+1]!;
 const toList=(a:M37Input)=>'values'in a?a.values:a.value===undefined?[]:[a.value];
 const y=toList(left),x=toList(right);
 if(y.length!==x.length)return err('#N/A');
 const moments=new StablePairedMoments();
 for(let j=0;j<x.length;j++){
  tick();const a=x[j]!,b=y[j]!;if(a.kind==='error')return a;if(b.kind==='error')return b;
  if(a.kind!=='number'||b.kind!=='number')continue;
  moments.add(a.value,b.value);
 }
 const n=moments.count;if(!n)return err('#DIV/0!');
 if(name==='COVAR'||name==='COVARIANCE.P')return num(moments.covariance(n));
 if(name==='COVARIANCE.S')return n<2?err('#DIV/0!'):num(moments.covariance(n-1));
 if(name==='CORREL'||name==='PEARSON'||name==='RSQ'){
  if(n<2||moments.x.normalizedM2<=0||moments.y.normalizedM2<=0)return err('#DIV/0!');
  const r=moments.correlation();return num(name==='RSQ'?r*r:r);
 }
 if(n<2||moments.x.normalizedM2<=0)return err('#DIV/0!');
 if(forecast){const v=numeric(scalarInput(args[0]));return typeof v==='number'?num(moments.predict(v)):v;}
 return num(name==='SLOPE'?moments.slope:moments.predict(0));
}
export function evaluateM37Range(name:string,args:readonly M37Input[],system:System,tick:Tick):M37Result{
 if(name==='WORKDAY'||name==='NETWORKDAYS')return workCalendar(name,args,system,tick);
 if(pairNames.has(name))return paired(name,args,tick);
 if(name==='NPV'||name==='IRR'){
  const flows:number[]=[];
  for(const arg of (name==='NPV'?args.slice(1):args.slice(0,1))){
   const values=gather(arg,tick);if(!Array.isArray(values))return values;
   for(const v of values){tick();flows.push(v);}
  }
  if(name==='NPV'){
   const rate=numeric(scalarInput(args[0]));if(typeof rate!=='number')return rate;
   if(rate===-1)return err('#DIV/0!');if(rate< -1)return unsupported();
   let value=0;for(let i=flows.length-1;i>=0;i--){tick();value=(value+flows[i]!)/(1+rate);}return num(value);
  }
  if(!flows.some(v=>v<0)||!flows.some(v=>v>0))return err('#NUM!');
  let changes=0,last=0,scale=0;
  for(const v of flows){tick();scale=Math.max(scale,Math.abs(v));if(v!==0){const sign=Math.sign(v);if(last&&sign!==last)changes++;last=sign;}}
  if(changes!==1)return unsupported(); // multiple roots require Excel guess-oracle fixtures
  const guess=numeric(scalarInput(args[1]),0.1);if(typeof guess!=='number')return guess;
  let r:number=guess;
  if(r<=-1)return err('#NUM!');
  for(let iteration=0;iteration<20;iteration++){
   tick();const factor=1/(1+r);let val=0,derivative=0;
   for(let i=flows.length-1;i>=0;i--){tick();derivative=derivative*factor+val;val=val*factor+flows[i]!/scale;}
   derivative*= -factor*factor;
   if(Math.abs(val)<1e-12)return num(r);
   if(!Number.isFinite(derivative)||derivative===0)return err('#NUM!');
   const next=r-val/derivative;
   if(!Number.isFinite(next)||next<=-1)return err('#NUM!');
   if(Math.abs(next-r)<=1e-10*Math.max(1,Math.abs(r)))return num(next);
   r=next;
  }
  return err('#NUM!');
 }
 const ranked=name==='RANK'||name.startsWith('RANK.'),quantile=name.startsWith('PERCENTILE')||name.startsWith('QUARTILE');
 const data=ranked?[args[1]!]:quantile?[args[0]!]:args;
 const values:number[]=[];
 for(const arg of data){const v=gather(arg,tick);if(!Array.isArray(v))return v;for(const x of v){tick();values.push(x);}}
 if(name==='GCD'||name==='LCM'){
  let value=name==='GCD'?0:1;
  for(const n of values){tick();if(n<0||!Number.isSafeInteger(Math.trunc(n)))return err('#NUM!');const x=Math.trunc(n),g=gcd(value,x,tick);value=name==='GCD'?g:value===0||x===0?0:(value/g)*x;if(!Number.isSafeInteger(value))return err('#NUM!');}
  return num(value);
 }
 if(name==='SUMSQ'){let sum=0;for(const x of values){tick();sum+=x*x;}return num(sum);}
 if(!values.length)return err(quantile?'#NUM!':ranked?'#N/A':'#DIV/0!');
 if(name==='AVEDEV'||name==='DEVSQ'){
  const moments=new StableMoments();for(const x of values){tick();moments.add(x);}
  if(name==='DEVSQ')return num(moments.variance(1));
  const sum=new StableSum();for(const x of values){tick();sum.add(Math.abs(moments.centered(x)));}return num(moments.restore(sum.mean(moments.count)));
 }
 if(ranked){
  const n=numeric(scalarInput(args[0])),order=numeric(scalarInput(args[2]));
  if(typeof n!=='number')return n;if(typeof order!=='number')return order;
  let less=0,equal=0,greater=0;for(const x of values){tick();if(x<n)less++;else if(x>n)greater++;else equal++;}
  if(!equal)return err('#N/A');return num((order===0?greater:less)+1+(name==='RANK.AVG'?(equal-1)/2:0));
 }
 if(quantile){
  const k=numeric(scalarInput(args[1]));if(typeof k!=='number')return k;
  const frac=name.startsWith('QUARTILE')?Math.trunc(k)/4:k;
  const exclusive=name.endsWith('.EXC');
  if(frac<0||frac>1||exclusive&&(frac===0||frac===1))return err('#NUM!');
  const at=exclusive?(values.length+1)*frac-1:(values.length-1)*frac;
  if(at<0||at>values.length-1)return err('#NUM!');
  values.sort((a,b)=>{tick();return a-b;});
  const i=Math.floor(at),j=Math.ceil(at);return num(interpolate(values[i]!,values[j]!,at-i));
 }
 return unsupported();
}
