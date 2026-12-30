// SPDX-License-Identifier: MIT
/** Original statistical tests over actual samples. No production scientific
 * library. Preserve positional pairing; never compact the two arrays
 * independently for paired/contingency/probability tests. */
import {StableMoments,StableSum,scalePow2} from './numerical-stability.js';
import type {CellValue} from '@office-ex/core';
import type {M37Result} from './m37-evaluator.js';
import type {M47Input} from './m47-evaluator.js';
import {normalCdf} from './probability-stability.js';
import {gammaPair,fPairLog,tTailLog} from './m50-evaluator.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Err=Extract<Scalar,{kind:'error'}>;
type Tick=()=>void;
const err=(value:Err['value']):Err=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const unsupported=():M37Result=>({kind:'unsupported'});
const paired=new Set(['CHITEST','CHISQ.TEST','TTEST','T.TEST','PROB']);
const two=new Set([...paired,'FTEST','F.TEST']);
export function m52Collection(name:string,i:number):boolean{return i===0||two.has(name)&&i===1;}
export function m52Dense(name:string,i:number):boolean{return paired.has(name)&&i<2;}
const list=(v:M47Input|undefined):readonly Scalar[]=>!v?[]:'values'in v?v.values:v.value===undefined?[]:[v.value];
const shape=(v:M47Input|undefined):readonly [number,number]=>[v?.rows??list(v).length,v?.columns??1];
function numeric(v:Scalar|undefined):number|Err{
 if(!v||v.kind==='blank')return 0;if(v.kind==='error')return v;if(v.kind==='number')return v.value;if(v.kind==='boolean')return Number(v.value);
 if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(v.value.trim()))return err('#VALUE!');
 const n=Number(v.value);return Number.isFinite(n)?n:err('#NUM!');
}
function atom(v:M47Input|undefined,fallback=0):number|Err{
 if(!v||'value'in v&&v.value===undefined)return fallback;
 if(!('value'in v))return err('#VALUE!');
 return numeric(v.value);
}
function numbers(v:M47Input|undefined,tick:Tick,strict=false):number[]|Err{
 const out:number[]=[];
 for(const x of list(v)){tick();if(x.kind==='error')return x;if(x.kind==='number')out.push(x.value);else if(strict)return err('#VALUE!');}
 return out;
}
function stats(v:readonly number[],tick:Tick):StableMoments{
 const m=new StableMoments();for(const x of v){tick();m.add(x);}return m;
}
function logHypot(a:number,b:number):number{
 const m=Math.max(a,b);return m===-Infinity?m:m+.5*Math.log1p(Math.exp(2*(Math.min(a,b)-m)));
}
/** t statistic via exact mean difference at the standard-error scale.
 * The fallback logarithm handles a quotient exceeding binary64. */
function logStatistic(a:StableMoments,b:StableMoments,logSe:number):number{
 const exponent=Math.floor(logSe/Math.LN2),d=Math.abs(a.meanDifferenceAt(b,exponent));
 return Number.isFinite(d)?Math.log(d)-(logSe-exponent*Math.LN2):a.logAbsMeanDifference(b)-logSe;
}
function probability(n:number):M37Result{return Number.isFinite(n)?num(Math.min(1,Math.max(0,n))):unsupported();}
export function evaluateM52Range(name:string,args:readonly M47Input[],tick:Tick):M37Result{
 const first=numbers(args[0],tick,name==='PROB'||name==='CHITEST'||name==='CHISQ.TEST');
 if(!Array.isArray(first))return first;
 if(name.startsWith('PERCENTRANK')){
  if(!first.length)return err('#NUM!');
  const x=atom(args[1]),raw=atom(args[2],3);if(typeof x!=='number')return x;if(typeof raw!=='number')return raw;
  const digits=Math.trunc(raw);if(digits<1)return err('#NUM!');if(digits>15)return unsupported();
  const n=first.length,exclusive=name==='PERCENTRANK.EXC';if(n===1&&!exclusive)return unsupported();
  first.sort((a,b)=>{tick();return a-b;});
  if(x<first[0]!||x>first[n-1]!)return err('#N/A');
  let hi=0;while(hi<n&&first[hi]!<x){tick();hi++;}
  let rank=hi;
  if(first[hi]!==x){
   // Interpolating across a repeated lower bound needs separate Excel
   // comparison; do not manufacture a rank for that unverified profile.
   if(hi>1&&first[hi-1]===first[hi-2])return unsupported();
   const lo=hi-1;rank=lo+(x-first[lo]!)/(first[hi]!-first[lo]!);
  }
  const p=exclusive?(rank+1)/(n+1):rank/(n-1),scale=10**digits,scaled=p*scale;
  const nearest=Math.round(scaled),adjusted=Math.abs(scaled-nearest)<=Math.abs(scaled)*Number.EPSILON*4?nearest:scaled;
  return num(Math.trunc(adjusted)/scale);
 }
 if(name==='ZTEST'||name==='Z.TEST'){
  if(!first.length)return err('#N/A');
  const x=atom(args[1]);if(typeof x!=='number')return x;
  const a=stats(first,tick),target=new StableMoments();target.add(x);
  let logSd:number;
  if(args[2]&&'value'in args[2]&&args[2].value!==undefined){
   const sigma=atom(args[2]);if(typeof sigma!=='number')return sigma;if(sigma<0)return err('#NUM!');if(sigma===0)return err('#DIV/0!');logSd=Math.log(sigma);
  }else{if(a.count<2||a.normalizedM2===0)return err('#DIV/0!');logSd=a.logDeviation(a.count-1);}
  const logSe=logSd-.5*Math.log(a.count),exponent=Math.floor(logSe/Math.LN2);
  const z=target.meanDifferenceAt(a,exponent)/Math.exp(logSe-exponent*Math.LN2);
  return probability(normalCdf(z,tick));
 }
 const isChi=name==='CHITEST'||name==='CHISQ.TEST';
 const isT=name==='TTEST'||name==='T.TEST';
 const second=numbers(args[1],tick,name==='PROB'||isChi);if(!Array.isArray(second))return second;
 if(name==='PROB'){
  if(first.length!==second.length)return err('#N/A');if(!first.length)return err('#NUM!');
  const lo=atom(args[2]);if(typeof lo!=='number')return lo;const hi=atom(args[3],lo);if(typeof hi!=='number')return hi;
  const total=new StableSum(),selected=new StableSum();for(let i=0;i<first.length;i++){tick();const p=second[i]!;if(p<=0||p>1)return err('#NUM!');total.add(p);if(first[i]!>=Math.min(lo,hi)&&first[i]!<=Math.max(lo,hi))selected.add(p);}
  if(Math.abs(total.value-1)>1e-12)return err('#NUM!');return probability(selected.value);
 }
 if(isChi){
  const [r,c]=shape(args[0]),[r2,c2]=shape(args[1]);
  if(first.length!==second.length||r!==r2||c!==c2||first.length<2)return err('#N/A');
  const df=r===1?c-1:c===1?r-1:(r-1)*(c-1);if(df<1||df>20000)return unsupported();
  const chi=new StableSum();let huge=false;for(let i=0;i<first.length;i++){tick();const a=first[i]!,b=second[i]!;if(b===0)return err('#DIV/0!');if(b<0||a<0)return err('#NUM!');const term=((a-b)/Math.sqrt(b))**2;if(!Number.isFinite(term))huge=true;else chi.add(term);}
  return probability(gammaPair(huge?Infinity:chi.value/2,df/2,tick)[1]);
 }
 if(!isT){
  const a=stats(first,tick),b=stats(second,tick);
  if(a.count<2||b.count<2||a.normalizedM2===0||b.normalizedM2===0)return err('#DIV/0!');
  if(a.count>20001||b.count>20001)return unsupported();
  const logRatio=2*(a.exponent-b.exponent)*Math.LN2+Math.log(a.normalizedM2/(a.count-1))-Math.log(b.normalizedM2/(b.count-1));
  const tails=fPairLog(logRatio,a.count-1,b.count-1,tick);
  return probability(2*Math.min(...tails));
 }
 const tailArg=atom(args[2]),typeArg=atom(args[3]);if(typeof tailArg!=='number')return tailArg;if(typeof typeArg!=='number')return typeArg;
 const tails=Math.trunc(tailArg),kind=Math.trunc(typeArg);if(![1,2].includes(tails)||![1,2,3].includes(kind))return err('#NUM!');
 let logT:number,df:number;
 if(kind===1){
  const left=list(args[0]),right=list(args[1]);
  if(left.length!==right.length)return err('#N/A');
  let magnitude=0;
  for(let i=0;i<left.length;i++){tick();const a=left[i]!,b=right[i]!;if(a.kind==='error')return a;if(b.kind==='error')return b;
   if(a.kind!=='number'||b.kind!=='number')return unsupported();
   magnitude=Math.max(magnitude,Math.abs(a.value),Math.abs(b.value));
  }
  const exponent=magnitude?Math.min(1023,Math.floor(Math.log2(magnitude))):0;
  const a=new StableMoments(),zero=new StableMoments();zero.add(0);
  for(let i=0;i<left.length;i++){tick();const x=(left[i] as {value:number}).value,y=(right[i] as {value:number}).value,d=x-y;
   a.add(Number.isFinite(d)?scalePow2(d,-exponent):scalePow2(x,-exponent)-scalePow2(y,-exponent));
  }
  if(a.count<2||a.normalizedM2===0)return err('#DIV/0!');
  logT=logStatistic(a,zero,a.logDeviation(a.count-1)-.5*Math.log(a.count));df=a.count-1;
 }else{
  const a=stats(first,tick),b=stats(second,tick);if(a.count<2||b.count<2)return err('#DIV/0!');
  const da=a.count-1,db=b.count-1,la=a.logDeviation(da),lb=b.logDeviation(db);
  if(la===-Infinity&&lb===-Infinity)return err('#DIV/0!');
  let logSe:number;
  if(kind===2){
   df=da+db;
   logSe=logHypot(la+.5*Math.log(da/df),lb+.5*Math.log(db/df))+.5*Math.log(1/a.count+1/b.count);
  }else{
   const v=la-.5*Math.log(a.count),w=lb-.5*Math.log(b.count);
   logSe=logHypot(v,w);df=1/(Math.exp(4*(v-logSe))/da+Math.exp(4*(w-logSe))/db);
  }
  logT=logStatistic(a,b,logSe);
 }
 if(Number.isNaN(logT)||!Number.isFinite(df)||df<1||df>20000)return unsupported();
 // Welch degrees of freedom are intentionally not truncated as TDIST would.
 return probability(tails*tTailLog(logT,df,tick));
}
