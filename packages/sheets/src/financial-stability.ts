// SPDX-License-Identifier: MIT
/** Bounded financial kernels for the admitted single-root profiles.
 * Log-rate coordinates avoid crossing r=-1; signed, normalized residuals
 * avoid overflow and a bracket certifies convergence rather than an
 * arbitrary absolute cash-flow tolerance. */
import {StableSum} from './numerical-stability.js';
type Tick=()=>void;
const MAX_LOG=Math.log(Number.MAX_VALUE);
const MIN_LOG=Math.log1p(-1+Number.EPSILON/2);
export function logRatio(a:number,b:number):number{
 if(a===b)return 0;
 const delta=(a-b)/b;
 return Number.isFinite(delta)&&Math.abs(delta)<.5?Math.log1p(delta):Math.log(a)-Math.log(b);
}
function logExprel(x:number):number{
 const a=Math.abs(x);
 if(a<.01){
  const q=x*x;
  // log(expm1(x)/x) = x/2 + x²/24 - x⁴/2880 + x⁶/181440 ...
  return x/2+q*(1/24+q*(-1/2880+q/181440));
 }
 if(x>50)return x+Math.log1p(-Math.exp(-x))-Math.log(x);
 return Math.log(Math.expm1(x)/x);
}
/** Log of the annuity factor at present or future value, divided by n.
 * Continuous at zero rates; annuity-due shifts one payment period. */
export function annuityLogRatio(t:number,n:number,type:number,present:boolean):number{
 return present?logExprel(-n*t)-logExprel(t)+(type)*t:
  logExprel(n*t)-logExprel(t)+type*t;
}
export function multiplyExp(value:number,exponent:number):number{
 if(value===0||exponent===0)return value;
 const factor=Math.exp(exponent),direct=value*factor;
 if(Number.isFinite(factor)&&factor>=2**-1022)return direct;
 // A factor can itself under/overflow while its product is representable.
 return Math.sign(value)*Math.exp(Math.log(Math.abs(value))+exponent);
}
function sumOf(a:number,b:number):number{
 const sum=new StableSum();sum.add(a);sum.add(b);return sum.value;
}
function factor(rate:number,n:number,type:number,present:boolean):number{
 if(rate===0)return n;
 const t=Math.log1p(rate),q=Math.expm1((present?-1:1)*n*t)*(present?-1:1)/rate;
 return q*(type===1?1+rate:1);
}
function annuityTerm(value:number,rate:number,n:number,type:number,present:boolean):number{
 if(value===0||n===0)return 0;
 const q=factor(rate,n,type,present),v=value*q;
 if(Number.isFinite(q)&&q!==0&&Number.isFinite(v)&&v!==0)return v;
 return multiplyExp(value,Math.log(n)+annuityLogRatio(Math.log1p(rate),n,type,present));
}
export function presentValue(rate:number,n:number,pmt:number,fv:number,type:number):number{
 return -sumOf(multiplyExp(fv,-n*Math.log1p(rate)),annuityTerm(pmt,rate,n,type,true));
}
export function futureValue(rate:number,n:number,pmt:number,pv:number,type:number):number{
 return -sumOf(multiplyExp(pv,n*Math.log1p(rate)),annuityTerm(pmt,rate,n,type,false));
}
export function loanPayment(rate:number,n:number,pv:number,fv:number,type:number):number{
 if(n===0)return NaN;
 // Use the representation whose lump-sum factor cannot overflow.
 const present=rate>=0,t=Math.log1p(rate),a=present?pv:fv,b=present?fv:pv;
 const exponent=(present?-1:1)*n*t;
 const sum=new StableSum();sum.add(a);
 if(Math.abs(exponent)<.5){sum.add(b);sum.add(b*Math.expm1(exponent));}
 else sum.add(multiplyExp(b,exponent));
 const numerator=sum.value,denominator=factor(rate,n,type,present);
 if(Number.isFinite(numerator)&&Number.isFinite(denominator)&&denominator!==0)return -numerator/denominator;
 const logDen=Math.log(n)+annuityLogRatio(t,n,type,present);
 return -sumOf(multiplyExp(a,-logDen),multiplyExp(b,exponent-logDen));
}
export function loanPeriods(rate:number,pmt:number,pv:number,fv:number,type:number):number{
 const magnitude=Math.max(Math.abs(pmt),Math.abs(pv),Math.abs(fv));
 if(!magnitude)return NaN;
 // Exact power-of-two normalization retains precision near zero.
 const scale=2**Math.min(1023,Math.floor(Math.log2(magnitude)));
 const p=pmt/scale,v=pv/scale,f=fv/scale;
 if(rate===0)return -sumOf(v,f)/p;
 const small=Math.abs(rate)<=1;
 const adjusted=p*(small?1+rate*type:1/rate+type);
 const r=small?rate:1;
 const denominator=sumOf(adjusted,r*v),numerator=sumOf(adjusted,-r*f);
 if(!denominator||!numerator||Math.sign(denominator)!==Math.sign(numerator))return NaN;
 const delta=-r*sumOf(v,f)/denominator;
 return (Math.abs(delta)<.5?Math.log1p(delta):logRatio(Math.abs(numerator),Math.abs(denominator)))/Math.log1p(rate);
}
export function loanInterest(rate:number,period:number,n:number,pv:number,fv:number,type:number,pmt:number):number{
 if(rate===0||type===1&&period===1)return 0;
 if(period===1)return -pv*rate;
 // Outstanding balance from remaining payments, not the subtraction of
 // two potentially enormous accumulated balances.
 const remaining=n-period+1;
 const balance=presentValue(rate,remaining,pmt,fv,type);
 return -balance*(type===1?rate/(1+rate):rate);
}
/** Exact sum of representable discounted terms. Do not hide overflow of an
 * individual discounted term or pretend cancellation at unbounded magnitudes. */
export function discountedValue(flows:readonly number[],times:readonly number[]|undefined,rate:number,offset:number,tick:Tick):number{
 const t=Math.log1p(rate),sum=new StableSum();
 for(let i=0;i<flows.length;i++){
  tick();const time=times?times[i]!:i+offset;
  const v=flows[i]!,exponent=-time*t;
  if(Math.abs(exponent)<.5){sum.add(v);sum.add(v*Math.expm1(exponent));}
  else sum.add(multiplyExp(v,exponent));
 }
 return sum.value;
}
/** Normalized signed sum; all finite input weights are fixed for the call.
 * Near the zero-rate point use expm1 increments, retaining a tiny residual
 * instead of rounding away the discount. Far away, normalize to the
 * largest log term so bracket evaluation cannot overflow. */
interface Term{value:number;log:number}
function balance(terms:readonly Term[],logs:readonly number[],tick:Tick):number{
 let maxLog=-Infinity,maxIndex=-1,near=true,maxValue=0;
 for(let i=0;i<terms.length;i++){
  tick();const v=terms[i]!.value,l=logs[i]!;
  if(!Number.isFinite(l))return NaN;
  if(!v)continue;
  const m=terms[i]!.log+l;if(m>maxLog){maxLog=m;maxIndex=i;}
  maxValue=Math.max(maxValue,Math.abs(v));if(Math.abs(l)>.5)near=false;
 }
 if(maxIndex<0)return 0;
 const sum=new StableSum();
 if(near){
  const scale=2**Math.min(1023,Math.floor(Math.log2(maxValue)));
  for(let i=0;i<terms.length;i++){
   tick();const value=terms[i]!.value/scale;sum.add(value);sum.add(value*Math.expm1(logs[i]!));
  }
 }else{
  const max=terms[maxIndex]!,anchor=logs[maxIndex]!;
  for(let i=0;i<terms.length;i++){
   tick();const term=terms[i]!;if(!term.value)continue;
   const ratio=term.value/Math.abs(max.value),exponent=logs[i]!-anchor;
   const weight=Math.abs(ratio)>=2**-1022&&Number.isFinite(ratio)&&Math.abs(exponent)<700?
    ratio*Math.exp(exponent):Math.sign(term.value)*Math.exp(term.log+logs[i]!-maxLog);
   sum.add(weight);
  }
 }
 return sum.value;
}
const term=(value:number):Term=>({value,log:value?Math.log(Math.abs(value)):-Infinity});
/** Bracket from zero and the user's guess; use bounded expansion and
 * safeguarded secant steps. Termination depends on log-rate interval size
 * (or an exactly zero computed balance), not absolute residual scale. */
export function solveLogRate(evaluate:(t:number)=>number,guess:number,tick:Tick):number{
 if(!Number.isFinite(guess)||guess<=-1)return NaN;
 const mid=Math.max(MIN_LOG,Math.min(MAX_LOG,Math.log1p(guess)));
 const f0=evaluate(0);if(!Number.isFinite(f0))return NaN;if(f0===0)return 0;
 const fm=mid===0?f0:evaluate(mid);if(!Number.isFinite(fm))return NaN;if(fm===0)return Math.expm1(mid);
 let a=Math.min(0,mid),b=Math.max(0,mid),fa=mid<0?fm:f0,fb=mid>0?fm:f0;
 let step=.25;
 for(let i=0;Math.sign(fa)===Math.sign(fb)&&i<16;i++){
  tick();
  if(a>MIN_LOG){a=Math.max(MIN_LOG,a-step);fa=evaluate(a);if(!Number.isFinite(fa))return NaN;if(fa===0)return Math.expm1(a);}
  if(Math.sign(fa)!==Math.sign(fb))break;
  if(b<MAX_LOG){b=Math.min(MAX_LOG,b+step);fb=evaluate(b);if(!Number.isFinite(fb))return NaN;if(fb===0)return Math.expm1(b);}
  if(a===MIN_LOG&&b===MAX_LOG)break;
  step*=2;
 }
 if(Math.sign(fa)===Math.sign(fb))return NaN;
 for(let i=0;i<192;i++){
  tick();const width=b-a,tolerance=Math.max(Number.MIN_VALUE,4*Number.EPSILON*Math.max(Math.abs(a),Math.abs(b)));
  if(width<=tolerance||a+width/2===a||a+width/2===b)return Math.expm1(Math.abs(fa)<Math.abs(fb)?a:b);
  const weight=Math.abs(fa)/(Math.abs(fa)+Math.abs(fb));
  // Residual scales vary with t; secant is only an acceleration, never
  // the convergence certificate. Periodic bisection prevents stagnation.
  const candidate=a+width*weight;
  const t=i%2===0&&candidate>a&&candidate<b&&Number.isFinite(candidate)?candidate:a+width/2;
  const f=evaluate(t);if(!Number.isFinite(f))return NaN;if(f===0)return Math.expm1(t);
  if(Math.sign(f)===Math.sign(fa)){a=t;fa=f;}else{b=t;fb=f;}
 }
 return NaN;
}
export function solveCashflowRate(flows:readonly number[],times:readonly number[]|undefined,guess:number,tick:Tick):number{
 const terms=flows.map(v=>{tick();return term(v);});
 const logs=new Array<number>(flows.length);
 return solveLogRate(t=>{
  for(let i=0;i<logs.length;i++){tick();logs[i]=-(times?times[i]!:i)*t;}
  return balance(terms,logs,tick);
 },guess,tick);
}
export function solveAnnuityRate(n:number,pmt:number,pv:number,fv:number,type:number,guess:number,tick:Tick):number{
 const scale=Math.max(Math.abs(pv),Math.abs(fv),Math.abs(pmt));
 if(!scale)return NaN;
 const binary=2**Math.min(1023,Math.floor(Math.log2(scale)));
 const payment=pmt/binary*n;
 if(!Number.isFinite(payment))return NaN;
 const terms=[term(pv/binary),term(payment),term(fv/binary)];
 return solveLogRate(t=>balance(terms,[0,annuityLogRatio(t,n,type,true),-n*t],tick),guess,tick);
}
export function modifiedRate(flows:readonly number[],finance:number,reinvest:number,tick:Tick):number{
 // Positive sums in log space keep the quotient finite even when either
 // independently discounted cash-flow total is outside binary64.
 const a=Math.log1p(finance),b=Math.log1p(reinvest),n=flows.length-1;
 const present:number[]=[],future:number[]=[],pv=new StableSum(),fv=new StableSum();
 for(let i=0;i<flows.length;i++){
  tick();const v=flows[i]!;
  if(v<0){present.push(Math.log(-v)-i*a);pv.add(multiplyExp(-v,-i*a));}
  else if(v>0){future.push(Math.log(v)+(n-i)*b);fv.add(multiplyExp(v,(n-i)*b));}
 }
 const logSum=(values:readonly number[])=>{
  let max=-Infinity;for(const v of values){tick();max=Math.max(max,v);}
  if(!Number.isFinite(max))return NaN;
  const sum=new StableSum();for(const v of values){tick();sum.add(Math.exp(v-max));}
  return max+Math.log(sum.value);
 };
 const p=pv.value,f=fv.value;
 return Math.expm1((Number.isFinite(p)&&p>0&&Number.isFinite(f)&&f>0?logRatio(f,p):logSum(future)-logSum(present))/n);
}

