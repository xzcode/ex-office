// SPDX-License-Identifier: MIT
/** Original bounded scalar probability kernels and discounted-security formulas.
 * Evaluate the smaller tail directly; inverse functions bracket and bisect
 * rather than subtracting a rounded-to-one CDF. All loops charge tick().
 * No external numerical runtime or platform date parsing. */
import type {CellValue} from '@office-ex/core';
import type {M37Result} from './m37-evaluator.js';
import {logGamma} from './m48-statistics.js';
import {evaluateM48Scalar} from './m48-evaluator.js';
import {serialToDate} from './formatting.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Err=Extract<Scalar,{kind:'error'}>;
type Tick=()=>void;
type System='1900'|'1904';
type Pair=readonly [number,number];
const err=(value:Err['value']):Err=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const unknown=():M37Result=>({kind:'unsupported'});
const EPS=3e-14,TINY=1e-300,ITER=2048;
const clamp=(x:number)=>Math.max(0,Math.min(1,x));
const nonzero=(x:number)=>Math.abs(x)<TINY?(x<0?-TINY:TINY):x;
const logBeta=(a:number,b:number)=>logGamma(a)+logGamma(b)-logGamma(a+b);
const pair=(v:number,right=false):Pair=>{const n=clamp(v);return right?[1-n,n]:[n,1-n];};
function betaFraction(a:number,b:number,x:number,tick:Tick):number{
 let c=1,d=1/nonzero(1-(a+b)*x/(a+1)),h=d;
 for(let m=1;m<=ITER;m++){
  tick();const m2=2*m;
  let k=m*(b-m)*x/((a-1+m2)*(a+m2));
  d=1/nonzero(1+k*d);c=nonzero(1+k/c);h*=d*c;
  k=-(a+m)*(a+b+m)*x/((a+m2)*(a+1+m2));
  d=1/nonzero(1+k*d);c=nonzero(1+k/c);
  const delta=d*c;h*=delta;
  if(Math.abs(delta-1)<=EPS)return h;
 }
 return NaN;
}
// Retain both logistic coordinates and their logarithms. In particular,
// 1-x is not a usable reconstruction of a tiny survival coordinate.
type Coordinates=readonly [number,number,number,number];
function logistic(logRatio:number):Coordinates{
 if(logRatio<=0){const e=Math.exp(logRatio),l=-Math.log1p(e);return [e/(1+e),1/(1+e),logRatio+l,l];}
 const e=Math.exp(-logRatio),l=-Math.log1p(e);return [1/(1+e),e/(1+e),l,-logRatio+l];
}
function betaCoordinates(q:Coordinates,a:number,b:number,tick:Tick):Pair{
 const [x,y,lx,ly]=q;
 if(lx===-Infinity)return [0,1];if(ly===-Infinity)return [1,0];
 const reflect=x>(a+1)/(a+b+2);
 const aa=reflect?b:a,bb=reflect?a:b;
 const fraction=betaFraction(aa,bb,reflect?y:x,tick);
 return pair(Math.exp(a*lx+b*ly-logBeta(a,b)+Math.log(fraction)-Math.log(aa)),reflect);
}
function betaPair(x:number,a:number,b:number,tick:Tick):Pair{
 if(x<=0)return [0,1];if(x>=1)return [1,0];
 return betaCoordinates([x,1-x,Math.log(x),Math.log1p(-x)],a,b,tick);
}
export function gammaPair(x:number,a:number,tick:Tick):Pair{
 if(x<=0)return [0,1];if(x===Infinity)return [1,0];
 const front=a*Math.log(x)-x-logGamma(a);
 if(x<a+1){
  let term=1/a,sum=term;
  for(let n=1;n<=ITER;n++){
   tick();term*=x/(a+n);sum+=term;
   if(Math.abs(term)<=Math.abs(sum)*EPS)return pair(Math.exp(Math.log(sum)+front));
  }
 }else{
  let b=x+1-a,c=1/TINY,d=1/nonzero(b),h=d;
  for(let i=1;i<=ITER;i++){
   tick();const k=-i*(i-a);b+=2;
   d=1/nonzero(k*d+b);c=nonzero(b+k/c);
   const delta=d*c;h*=delta;
   if(Math.abs(delta-1)<=EPS)return pair(Math.exp(front+Math.log(h)),true);
  }
 }
 return [NaN,NaN];
}
function studentCoordinates(logX:number,n:number):Coordinates{return logistic(2*logX-Math.log(n));}
function tCentral(x:number,n:number,tick:Tick):number{
 if(x===0)return 0;
 return betaCoordinates(studentCoordinates(Math.log(x),n),.5,n/2,tick)[0];
}
export function tTailLog(logX:number,n:number,tick:Tick):number{
 if(logX===-Infinity)return .5;if(logX===Infinity)return 0;
 const [x,y,lx,ly]=studentCoordinates(logX,n);
 if(x<.1)return .5-.5*betaCoordinates([x,y,lx,ly],.5,n/2,tick)[0];
 return betaCoordinates([y,x,ly,lx],n/2,.5,tick)[0]/2;
}
export function tTail(x:number,n:number,tick:Tick):number{return tTailLog(Math.log(Math.abs(x)),n,tick);}
export function fPairLog(logX:number,n:number,m:number,tick:Tick):Pair{
 return betaCoordinates(logistic(logX+Math.log(n)-Math.log(m)),n/2,m/2,tick);
}
export function fPair(x:number,n:number,m:number,tick:Tick):Pair{return fPairLog(Math.log(x),n,m,tick);}
/** Monotonic inverse on representable positive binary64 coordinates.
 * Logarithmic bracketing spans both small and large quantiles; no fixed
 * absolute x tolerance and no subtraction of a rounded-to-one CDF. */
function inverse(fn:(x:number)=>Pair,p:number,right:boolean,tick:Tick,max?:number):number{
 let lo=Math.log(Number.MIN_VALUE),hi=Math.log(max??Number.MAX_VALUE);
 const select=(v:Pair)=>v[right?1:0];
 const before=(v:number)=>right?v>p:v<p;
 const f0=select(fn(Number.MIN_VALUE)),f1=select(fn(max??Number.MAX_VALUE));
 if(!Number.isFinite(f0)||!Number.isFinite(f1)||!before(f0)&&f0!==p||before(f1))return NaN;
 if(f0===p)return Number.MIN_VALUE;if(f1===p)return max??Number.MAX_VALUE;
 for(let i=0;i<100;i++){
  tick();const mid=lo+(hi-lo)/2;
  if(mid===lo||mid===hi||hi-lo<=4*Number.EPSILON*Math.max(1,Math.abs(mid)))return Math.exp(mid);
  const value=select(fn(Math.exp(mid)));
  if(!Number.isFinite(value))return NaN;
  if(value===p)return Math.exp(mid);
  if(before(value))lo=mid;else hi=mid;
 }
 return NaN;
}
const MIN_INVERSE_P=1e-100;
function quantile(fn:(x:number)=>Pair,p:number,right:boolean,tick:Tick,max?:number):M37Result{
 if(p<0||p>1)return err('#NUM!');
 if(!right&&p===0||right&&p===1)return num(0);
 if(!right&&p===1||right&&p===0)return max===undefined?unknown():num(max);
 if(p>.5){p=1-p;right=!right;}
 if(p<MIN_INVERSE_P)return unknown();
 const x=inverse(fn,p,right,tick,max);
 return Number.isFinite(x)?num(x):unknown();
}
function studentInverse(tail:number,n:number,tick:Tick):number{
 if(tail===.5)return 0;
 if(tail<MIN_INVERSE_P)return NaN;
 if(tail>.25)return inverse(x=>pair(tCentral(x,n,tick)),1-2*tail,false,tick);
 return inverse(x=>pair(tTail(x,n,tick),true),tail,true,tick);
}
const shape=(n:number)=>n>=.01&&n<=10000;
const df=(n:number)=>Math.trunc(n);
function densityAtZero(a:number,scale:number):M37Result{return a<1?err('#NUM!'):num(a===1?1/scale:0);}
function finiteResult(n:number):M37Result{return Number.isFinite(n)?num(n):unknown();}
function numeric(v:Scalar|undefined,defaultValue=0):number|Err{
 if(v===undefined)return defaultValue;
 if(v.kind==='error')return v;
 if(v.kind==='blank')return 0;
 if(v.kind==='number')return Number.isFinite(v.value)?v.value:err('#NUM!');
 if(v.kind==='boolean')return Number(v.value);
 if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(v.value.trim()))return err('#VALUE!');
 const n=Number(v.value);return Number.isFinite(n)?n:err('#NUM!');
}
function logical(v:Scalar|undefined):number|Err{
 if(v?.kind==='string'){if(/^true$/i.test(v.value))return 1;if(/^false$/i.test(v.value))return 0;return err('#VALUE!');}
 const n=numeric(v);return typeof n==='number'?Number(n!==0):n;
}
const flags:Readonly<Record<string,number>>={'BETA.DIST':3,'GAMMA.DIST':3,GAMMADIST:3,'CHISQ.DIST':2,'F.DIST':3,'T.DIST':2};
const financial=new Set(['DISC','INTRATE','RECEIVED','PRICEDISC','YIELDDISC','TBILLPRICE','TBILLYIELD','TBILLEQ']);
function security(name:string,v:number[],s:System,tick:Tick):M37Result{
 const [rawA=0,rawB=0,c=0,d=0,basis=0]=v,a=Math.trunc(rawA),b=Math.trunc(rawB),k=Math.trunc(basis);
 const last=s==='1900'?2958465:2957003;
 if(a<0||b>last||a>last||b<0)return err('#VALUE!');
 if(s==='1900'&&a<367)return unknown();
 if(b<a||b===a&&name!=='TBILLPRICE'&&name!=='TBILLEQ'||c<=0)return err('#NUM!');
 if(name.startsWith('TBILL')){
  const days=b-a,da=serialToDate(a,s),db=serialToDate(b,s);
  const afterYear=db.year>da.year+1||db.year===da.year+1&&(db.month>da.month||db.month===da.month&&db.day>da.day);
  if(afterYear)return err('#NUM!');
  if(name==='TBILLYIELD')return num((100-c)/c*360/days);
  if(name==='TBILLPRICE'){const price=100*(1-c*days/360);return price<=0?err('#NUM!'):num(price);}
  // The short-term bond equivalent convention is distinct from the
  // longer Treasury-bill profile; keep maturities beyond 182 days guarded.
  if(days>182)return unknown();
  const denominator=360-c*days;return denominator<=0?err('#NUM!'):num(365*c/denominator);
 }
 if(d<=0||k<0||k>4)return err('#NUM!');
 const fraction=evaluateM48Scalar('YEARFRAC',[num(a),num(b),num(k)],s,tick);
 if(fraction.kind!=='number')return fraction;
 const t=fraction.value;if(t<=0)return err('#NUM!');
 switch(name){
 case 'DISC':return num((d-c)/d/t);
 case 'INTRATE':case 'YIELDDISC':return num((d-c)/c/t);
 case 'RECEIVED':return d*t>=1?err('#NUM!'):num(c/(1-d*t));
 case 'PRICEDISC':return num(d*(1-c*t));
 default:return unknown();
 }
}
export function evaluateM50Scalar(name:string,args:readonly (Scalar|undefined)[],s:System,tick:Tick):M37Result{
 const vals:number[]=[];
 const firstError=args.find((v):v is Err=>v?.kind==='error');if(firstError)return firstError;
 if(financial.has(name)&&args.slice(0,2).some(v=>v?.kind==='string'))return unknown();
 for(const [i,v]of args.entries()){
  const n=i===flags[name]?logical(v):numeric(v);
  if(typeof n!=='number')return n;vals.push(n);
 }
 const [a=0,b=0,c=0,d=0]=vals;
 if(financial.has(name))return security(name,vals,s,tick);
 if(name==='BETADIST'||name==='BETAINV'||name.startsWith('BETA.')){
  const modern=name==='BETA.DIST',inv=name==='BETAINV'||name==='BETA.INV';
  const l=args[modern?4:3]===undefined?0:vals[modern?4:3]!,h=args[modern?5:4]===undefined?1:vals[modern?5:4]!;
  if(b<=0||c<=0||!(h>l)||!Number.isFinite(h-l))return err('#NUM!');
  if(!shape(b)||!shape(c))return unknown();
  if(inv){
   if(a<=0||a>1)return err('#NUM!');
   if(a===1)return num(h);
   const reflect=a>.5,x=quantile(v=>betaPair(v,reflect?c:b,reflect?b:c,tick),reflect?1-a:a,false,tick,1);
   return x.kind==='number'?num(reflect?h-(h-l)*x.value:l+(h-l)*x.value):x;
  }
  if(a<l||a>h)return err('#NUM!');
  const x=(a-l)/(h-l);
  if(!modern||d!==0)return finiteResult(betaPair(x,b,c,tick)[0]);
  if(x===0)return densityAtZero(b,(h-l)/c);
  if(x===1)return densityAtZero(c,(h-l)/b);
  return finiteResult(Math.exp((b-1)*Math.log(x)+(c-1)*Math.log1p(-x)-logBeta(b,c)-Math.log(h-l)));
 }
 if(name==='GAMMADIST'||name==='GAMMAINV'||name.startsWith('GAMMA.')){
  if(b<=0||c<=0)return err('#NUM!');if(!shape(b))return unknown();
  if(name==='GAMMAINV'||name==='GAMMA.INV'){
   const x=quantile(v=>gammaPair(v,b,tick),a,false,tick);
   return x.kind==='number'?num(x.value*c):x;
  }
  if(a<0)return err('#NUM!');
  if(d!==0)return finiteResult(gammaPair(a/c,b,tick)[0]);
  if(a===0)return densityAtZero(b,c);
  const x=a/c;if(!Number.isFinite(x))return num(0);
  return finiteResult(Math.exp((b-1)*Math.log(x)-x-logGamma(b)-Math.log(c)));
 }
 if(name==='CHIDIST'||name==='CHIINV'||name.startsWith('CHISQ.')){
  const n=df(b);if(n<1||n>1e10)return err('#NUM!');if(n>20000)return unknown();
  const f=(x:number)=>gammaPair(x/2,n/2,tick);
  if(name.includes('INV'))return quantile(f,a,name!=='CHISQ.INV',tick);
  if(a<0)return err('#NUM!');
  if(name!=='CHISQ.DIST')return finiteResult(f(a)[1]);
  if(c!==0)return finiteResult(f(a)[0]);
  if(a===0)return densityAtZero(n/2,2);
  return finiteResult(Math.exp((n/2-1)*Math.log(a/2)-a/2-logGamma(n/2))/2);
 }
 if(name==='FDIST'||name==='FINV'||name.startsWith('F.')){
  const n=df(b),m=df(c);
  if(n<1||m<1||n>1e10||m>1e10)return err('#NUM!');if(n>20000||m>20000)return unknown();
  const f=(x:number)=>fPair(x,n,m,tick);
  if(name.includes('INV'))return quantile(f,a,name!=='F.INV',tick);
  if(a<0)return err('#NUM!');
  if(name!=='F.DIST')return finiteResult(f(a)[1]);
  if(d!==0)return finiteResult(f(a)[0]);
  if(a===0)return densityAtZero(n/2,1);
  const lx=Math.log(a),q=logistic(lx+Math.log(n)-Math.log(m));
  return finiteResult(Math.exp(n/2*q[2]+m/2*q[3]-logBeta(n/2,m/2)-lx));
 }
 if(name==='CONFIDENCE.T'){
  const size=df(c);if(a<=0||a>=1||b<=0||size<1)return err('#NUM!');if(size===1)return err('#DIV/0!');if(size>20001||a/2<MIN_INVERSE_P)return unknown();
  const x=studentInverse(a/2,size-1,tick);
  return finiteResult((x/Math.sqrt(size))*b);
 }
 if(name==='TDIST'||name==='TINV'||name.startsWith('T.')){
  const n=df(b);if(n<1)return err('#NUM!');if(n>20000)return unknown();
  if(name.includes('INV')){
   if(a<=0||a>1)return err('#NUM!');
   const two=name!=='T.INV';
   if(!two&&a===1)return unknown();
   const p=two?a/2:Math.min(a,1-a);
   const x=studentInverse(p,n,tick);
   return finiteResult(!two&&a<.5?-x:x);
  }
  if(name==='TDIST'||name==='T.DIST.2T'||name==='T.DIST.RT'){
   if(a<0)return err('#NUM!');
   const tails=name==='TDIST'?df(c):name==='T.DIST.2T'?2:1;
   if(tails!==1&&tails!==2)return err('#NUM!');
   return finiteResult(tails*tTail(a,n,tick));
  }
  if(c!==0){const tail=tTail(Math.abs(a),n,tick);return finiteResult(a<0?tail:1-tail);}
  const q=studentCoordinates(Math.log(Math.abs(a)),n);
  return finiteResult(Math.exp(logGamma((n+1)/2)-logGamma(n/2)-.5*Math.log(n*Math.PI)+(n+1)/2*q[3]));
 }
 return unknown();
}
