// SPDX-License-Identifier: MIT
/** Independent bounded distribution kernels. No production scientific-library
 * dependency; all iterations charge the workbook calculation budget. */
import {BinomialWeights} from './binomial-stability.js';
import {normalInverseLogTail} from './probability-stability.js';
import type {CellValue} from '@office-ex/core';
import {evaluateM47Scalar} from './m47-evaluator.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type ErrorValue=Extract<Scalar,{kind:'error'}>;
type Tick=()=>void;
type Result=Scalar|{kind:'unsupported'};
const err=(value:ErrorValue['value']):ErrorValue=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const bound=(v:number)=>Math.max(0,Math.min(1,v));
const logSqrtTwoPi=0.9189385332046727;
// Lanczos approximation derived from the convergent gamma integral. Use
// positive real arguments here; reflect only in GAMMA's scalar kernel.
const coeff=[676.5203681218851,-1259.1392167224028,771.3234287776531,-176.6150291621406,12.507343278686905,-0.13857109526572012,9.984369578019572e-6,1.5056327351493116e-7];
export function logGamma(z:number):number{
 if(z<0.5)return Math.log(Math.PI)-Math.log(Math.sin(Math.PI*z))-logGamma(1-z);
 z--;let a=0.9999999999998099;for(let i=0;i<coeff.length;i++)a+=coeff[i]!/(z+i+1);
 const t=z+7.5;return logSqrtTwoPi+(z+0.5)*Math.log(t)-t+Math.log(a);
}
const logChoose=(n:number,k:number)=>logGamma(n+1)-logGamma(k+1)-logGamma(n-k+1);
function sumLogs(start:number,end:number,logTerm:(k:number)=>number,tick:Tick):number{
 // log-sum-exp avoids an underflowed first probability in long tails.
 let max=-Infinity,acc=0;
 for(let k=start;k<=end;k++){tick();const v=logTerm(k);if(v===-Infinity)continue;if(v>max){acc=acc*Math.exp(max-v)+1;max=v;}else acc+=Math.exp(v-max);}
 return max===-Infinity?0:bound(Math.exp(max+Math.log(acc)));
}
const binomial=(k:number,n:number,p:number,cumulative:boolean,tick:Tick)=>{
 if(p===0)return cumulative||k===0?1:0;if(p===1)return k===n?1:0;
 const log=(i:number)=>logChoose(n,i)+i*Math.log(p)+(n-i)*Math.log1p(-p);
 // Small coefficients can be evaluated directly without cancellation in
 // three log-gamma terms. Keep the tail-safe log path for larger n or
 // underflow-prone probability powers.
 const point=(i:number)=>{
  if(n<=64){
   const left=p**i,right=(1-p)**(n-i);
   if(left>=1e-280&&right>=1e-280){
    let coefficient=1;const m=Math.min(i,n-i);
    for(let j=1;j<=m;j++){tick();coefficient=coefficient*(n-m+j)/j;}
    return coefficient*left*right;
   }
  }
  return Math.exp(log(i));
 };
 if(!cumulative)return bound(point(k));
 if(n<=64){let total=0;for(let i=0;i<=k;i++){tick();total+=point(i);}return bound(total);}
 return sumLogs(0,k,log,tick);
};
function normal(name:string,args:number[],tick:Tick):number|ErrorValue{
 const v=evaluateM47Scalar(name,args.map(value=>({kind:'number',value})),'1900',tick);
 return v.kind==='number'?v.value:v.kind==='error'?v:err('#NUM!');
}
export const DISTRIBUTIONS=new Set(['BINOMDIST','BINOM.DIST','CRITBINOM','BINOM.INV','POISSON','POISSON.DIST','EXPONDIST','EXPON.DIST','WEIBULL','WEIBULL.DIST','LOGNORMDIST','LOGNORM.DIST','LOGINV','LOGNORM.INV','CONFIDENCE','CONFIDENCE.NORM','GAMMALN','GAMMALN.PRECISE','GAMMA','NEGBINOMDIST','NEGBINOM.DIST','HYPGEOMDIST','HYPGEOM.DIST','FISHER','FISHERINV']);
export function distribution(name:string,v:number[],tick:Tick):Result{
 const [a=0,b=0,c=0,d=0,e=0]=v;
 if(name==='FISHER')return Math.abs(a)>=1?err('#NUM!'):num(Math.atanh(a));
 if(name==='FISHERINV')return num(Math.tanh(a));
 if(name==='GAMMALN'||name==='GAMMALN.PRECISE')return a<=0?err('#NUM!'):num(logGamma(a));
 if(name==='GAMMA'){
  if(a===0||a<0&&Number.isInteger(a))return err('#NUM!');
  if(a>171.624)return err('#NUM!');
  return a>0?num(Math.exp(logGamma(a))):num(Math.PI/(Math.sin(Math.PI*a)*Math.exp(logGamma(1-a))));
 }
 if(name==='CONFIDENCE'||name==='CONFIDENCE.NORM'){
  const n=Math.trunc(c);if(a<=0||a>=1||b<=0||n<1)return err('#NUM!');
  const z=normalInverseLogTail(Math.log(a)-Math.LN2,tick);return num((z/Math.sqrt(n))*b);
 }
 if(name==='LOGINV'||name==='LOGNORM.INV'){
  if(a<=0||a>=1||c<=0)return err('#NUM!');
  const z=normal('NORM.INV',[a,b,c],tick);return typeof z==='number'?num(Math.exp(z)):z;
 }
 if(name==='LOGNORMDIST'||name==='LOGNORM.DIST'){
  if(a<=0||c<=0)return err('#NUM!');const z=(Math.log(a)-b)/c;
  if(name==='LOGNORMDIST'||d!==0){const x=normal('NORMSDIST',[z],tick);return typeof x==='number'?num(x):x;}
  return num(Math.exp(-z*z/2-.5*Math.log(2*Math.PI)-Math.log(a)-Math.log(c)));
 }
 if(name==='EXPONDIST'||name==='EXPON.DIST'){
  if(a<0||b<=0)return err('#NUM!');return num(c!==0?-Math.expm1(-b*a):b*Math.exp(-b*a));
 }
 if(name==='WEIBULL'||name==='WEIBULL.DIST'){
  if(a<0||b<=0||c<=0)return err('#NUM!');const power=(a/c)**b;
  if(d!==0)return num(-Math.expm1(-power));
  return num(b/c*(a/c)**(b-1)*Math.exp(-power));
 }
 if(name==='BINOMDIST'||name==='BINOM.DIST'){
  const k=Math.trunc(a),n=Math.trunc(b);if(k<0||n<0||k>n||c<0||c>1)return err('#NUM!');
  if(n>100000||d!==0&&k>10000)return {kind:'unsupported'};
  if(n<=10000&&c>0&&c<1){const w=new BinomialWeights(n,c,tick);return num(d!==0?w.cdf(k):w.mass(k));}
  return num(binomial(k,n,c,d!==0,tick));
 }
 if(name==='BINOM.INV'||name==='CRITBINOM'){
  const n=Math.trunc(a);if(n<0||b<0||b>1||c<=0||c>=1)return err('#NUM!');if(n>10000)return {kind:'unsupported'};
  if(b===0)return num(0);if(b===1)return num(n);
  const k=new BinomialWeights(n,b,tick).inverse(c);return k===undefined?{kind:'unsupported'}:num(k);
 }
 if(name==='POISSON'||name==='POISSON.DIST'){
  const k=Math.trunc(a);if(k<0||b<0)return err('#NUM!');if(b===0)return num(c!==0||k===0?1:0);
  if(k>100000||c!==0&&k>10000)return {kind:'unsupported'};
  const log=(i:number)=>-b+i*Math.log(b)-logGamma(i+1);
  return num(c!==0?sumLogs(0,k,log,tick):bound(Math.exp(log(k))));
 }
 if(name==='NEGBINOMDIST'||name==='NEGBINOM.DIST'){
  const f=Math.trunc(a),s=Math.trunc(b);if(f<0||s<1||c<0||c>1)return err('#NUM!');
  if(c===0)return num(0);if(c===1)return num(d!==0||f===0?1:0);
  if(f+s>100000||d!==0&&f>10000)return {kind:'unsupported'};
  const log=(i:number)=>logChoose(i+s-1,i)+s*Math.log(c)+i*Math.log1p(-c);
  return num(d!==0?sumLogs(0,f,log,tick):bound(Math.exp(log(f))));
 }
 if(name==='HYPGEOMDIST'||name==='HYPGEOM.DIST'){
  const k=Math.trunc(a),n=Math.trunc(b),K=Math.trunc(c),N=Math.trunc(d),lo=Math.max(0,n-(N-K)),hi=Math.min(n,K);
  if(N<1||K<0||K>N||n<1||n>N||k<lo||k>hi)return err('#NUM!');
  if(N>100000||e!==0&&k-lo>10000)return {kind:'unsupported'};
  const log=(i:number)=>logChoose(K,i)+logChoose(N-K,n-i)-logChoose(N,n);
  return num(e!==0?sumLogs(lo,k,log,tick):bound(Math.exp(log(k))));
 }
 return {kind:'unsupported'};
}
