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
function betaPair(x:number,a:number,b:number,tick:Tick):Pair{
 if(x<=0)return [0,1];if(x>=1)return [1,0];
 if(x>(a+1)/(a+b+2)){
  const v=betaPair(1-x,b,a,tick);return [v[1],v[0]];
 }
 const front=Math.exp(a*Math.log(x)+b*Math.log1p(-x)-logBeta(a,b));
 return pair(front*betaFraction(a,b,x,tick)/a);
}
export function gammaPair(x:number,a:number,tick:Tick):Pair{
 if(x<=0)return [0,1];if(x===Infinity)return [1,0];
 const front=Math.exp(a*Math.log(x)-x-logGamma(a));
 if(x<a+1){
  let term=1/a,sum=term;
  for(let n=1;n<=ITER;n++){
   tick();term*=x/(a+n);sum+=term;
   if(Math.abs(term)<=Math.abs(sum)*EPS)return pair(sum*front);
  }
 }else{
  let b=x+1-a,c=1/TINY,d=1/nonzero(b),h=d;
  for(let i=1;i<=ITER;i++){
   tick();const k=-i*(i-a);b+=2;
   d=1/nonzero(k*d+b);c=nonzero(b+k/c);
   const delta=d*c;h*=delta;
   if(Math.abs(delta-1)<=EPS)return pair(front*h,true);
  }
 }
 return [NaN,NaN];
}
export function tTail(x:number,n:number,tick:Tick):number{
 if(x===0)return .5;
 return betaPair(n/(n+x*x),n/2,.5,tick)[0]/2;
}
export function fPair(x:number,n:number,m:number,tick:Tick):Pair{
 if(x===0)return [0,1];
 const ratio=n/m*x;
 if(ratio<=1)return betaPair(ratio/(1+ratio),n/2,m/2,tick);
 const q=betaPair(1/(1+ratio),m/2,n/2,tick);return [q[1],q[0]];
}
/** Inverse over a nonnegative domain, using a directly evaluated tail.
 * Finite profile: a bracket up to 1e14, inverse probability >= 1e-12. */
function inverse(fn:(x:number)=>Pair,p:number,right:boolean,tick:Tick,max?:number):number{
 let lo=0,hi=max??1;
 const before=(v:Pair)=>right?v[1]>p:v[0]<p;
 let v=fn(hi);
 if(!Number.isFinite(v[0])||!Number.isFinite(v[1]))return NaN;
 if(max===undefined)while(before(v)&&hi<1e14){tick();hi*=2;v=fn(hi);if(!Number.isFinite(v[0])||!Number.isFinite(v[1]))return NaN;}
 if(before(v))return NaN;
 for(let i=0;i<180;i++){
  tick();const mid=lo+(hi-lo)/2;
  if(mid===lo||mid===hi)return mid;
  const val=fn(mid);
  if(!Number.isFinite(val[0])||!Number.isFinite(val[1]))return NaN;
  if(before(val))lo=mid;else hi=mid;
  if(hi-lo<=Math.max(1e-300,Math.abs(mid)*EPS))return lo+(hi-lo)/2;
 }
 return NaN;
}
function quantile(fn:(x:number)=>Pair,p:number,right:boolean,tick:Tick,max?:number):M37Result{
 if(p<0||p>1)return err('#NUM!');
 if(!right&&p===0||right&&p===1)return num(0);
 if(!right&&p===1||right&&p===0)return max===undefined?unknown():num(max);
 // Use the smaller tail for precision and keep extreme inversions protected.
 if(p>.5){p=1-p;right=!right;}
 if(p<1e-12)return unknown();
 const x=inverse(fn,p,right,tick,max);
 return Number.isFinite(x)?num(x):unknown();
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
   const x=quantile(v=>betaPair(v,b,c,tick),a,false,tick,1);
   return x.kind==='number'?num(l+(h-l)*x.value):x;
  }
  if(a<l||a>h)return err('#NUM!');
  const x=(a-l)/(h-l);
  if(!modern||d!==0)return finiteResult(betaPair(x,b,c,tick)[0]);
  if(x===0)return densityAtZero(b,(h-l)/c);
  if(x===1)return densityAtZero(c,(h-l)/b);
  return finiteResult(Math.exp((b-1)*Math.log(x)+(c-1)*Math.log1p(-x)-logBeta(b,c))/(h-l));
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
  return finiteResult(Math.exp((b-1)*Math.log(x)-x-logGamma(b))/c);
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
  return finiteResult(Math.exp(n/2*Math.log(n/m)+(n/2-1)*Math.log(a)-(n+m)/2*Math.log1p(n/m*a)-logBeta(n/2,m/2)));
 }
 if(name==='CONFIDENCE.T'){
  const size=df(c);if(a<=0||a>=1||b<=0||size<1)return err('#NUM!');if(size===1)return err('#DIV/0!');if(size>20001||a<2e-12)return unknown();
  const x=inverse(v=>pair(tTail(v,size-1,tick),true),a/2,true,tick);
  return finiteResult(x*b/Math.sqrt(size));
 }
 if(name==='TDIST'||name==='TINV'||name.startsWith('T.')){
  const n=df(b);if(n<1)return err('#NUM!');if(n>20000)return unknown();
  if(name.includes('INV')){
   if(a<=0||a>1)return err('#NUM!');
   const two=name!=='T.INV';
   if(!two&&a===1)return unknown();
   const p=two?a/2:Math.min(a,1-a);
   if(p===.5)return num(0);if(p<1e-12)return unknown();
   const x=inverse(v=>pair(tTail(v,n,tick),true),p,true,tick);
   return finiteResult(!two&&a<.5?-x:x);
  }
  if(name==='TDIST'||name==='T.DIST.2T'||name==='T.DIST.RT'){
   if(a<0)return err('#NUM!');
   const tails=name==='TDIST'?df(c):name==='T.DIST.2T'?2:1;
   if(tails!==1&&tails!==2)return err('#NUM!');
   return finiteResult(tails*tTail(a,n,tick));
  }
  if(c!==0){const tail=tTail(Math.abs(a),n,tick);return finiteResult(a<0?tail:1-tail);}
  return finiteResult(Math.exp(logGamma((n+1)/2)-logGamma(n/2)-.5*Math.log(n*Math.PI)-(n+1)/2*Math.log1p(a*a/n)));
 }
 return unknown();
}
