// SPDX-License-Identifier: MIT
/** Bounded real integer-order Bessel functions. DLMF 10.2, 10.9, 10.25,
 * 10.32. Numerical convergence and cancellation guards are intentional. */
import type {CellValue} from '@office-ex/core';
import type {M37Result} from './m37-evaluator.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Tick=()=>void;
const unknown=():M37Result=>({kind:'unsupported'});
const err=(value:'#NUM!'|'#VALUE!'):Scalar=>({kind:'error',value});
const num=(value:number):M37Result=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:unknown();
// Eight-node Gauss-Legendre rule with composite refinement, independent
// of the amplitude of a scaled tail integral.
const points=[.1834346424956498,.5255324099163290,.7966664774136267,.9602898564975363];
const weights=[.3626837833783620,.3137066458778873,.2223810344533745,.1012285362903763];
function integrate(f:(t:number)=>number,a:number,b:number,tick:Tick):number{
 let before=NaN;
 for(let count=16;count<=4096;count*=2){
  const h=(b-a)/count/2;let sum=0,correction=0;
  for(let i=0;i<count;i++){
   const mid=a+(2*i+1)*h;
   for(let j=0;j<points.length;j++){
    tick();const dx=h*points[j]!;
    const v=weights[j]!*(f(mid-dx)+f(mid+dx))-correction,next=sum+v;
    correction=(next-sum)-v;sum=next;
   }
  }
  const current=sum*h;
  if(Number.isFinite(before)&&Math.abs(current-before)<=2e-13*Math.max(Math.abs(current),1e-12))return current;
  before=current;
 }
 return NaN;
}
function series(x:number,n:number,modified:boolean,tick:Tick):number{
 let term=1;
 for(let k=1;k<=n;k++){tick();term*=x/(2*k);}
 if(term===0)return NaN;
 let sum=term,absSum=Math.abs(term),correction=0;
 for(let k=1;k<=1024;k++){
  tick();term*=(modified?1:-1)*(x*x/4)/(k*(k+n));
  absSum+=Math.abs(term);
  const add=term-correction,next=sum+add;correction=(next-sum)-add;sum=next;
  if(!Number.isFinite(sum)||!Number.isFinite(absSum))return NaN;
  if(Math.abs(term)<=Math.abs(sum)*2e-16){
   if(!modified&&absSum*Number.EPSILON>Math.abs(sum)*5e-11)return NaN;
   return sum;
  }
 }
 return NaN;
}
function tail(x:number,n:number,modified:boolean,tick:Tick):number{
 const log=(t:number)=>n*t-x*(modified?Math.cosh(t):Math.sinh(t));
 const peak=modified?Math.asinh(n/x):n>x?Math.acosh(n/x):0;
 const scale=log(peak);
 let end=Math.max(1,peak+1);
 // At the endpoint log has strictly decreasing derivative. Bound the
 // omitted monotone tail by exp(log(end)-scale)/abs(log'(end)).
 while(end<32){
  tick();const slope=x*(modified?Math.sinh(end):Math.cosh(end))-n;
  if(slope>1&&log(end)-scale<-45)break;
  end+=1;
 }
 if(end>=32)return NaN;
 const scaled=integrate(t=>{
  const first=Math.exp(log(t)-scale),second=Math.exp(-n*t-x*(modified?Math.cosh(t):Math.sinh(t))-scale);
  return modified?(first+second)/2:first+(n%2?-second:second);
 },0,end,tick);
 return scaled*Math.exp(scale);
}
export function bessel(name:string,x:number,rawOrder:number,tick:Tick):M37Result{
 if(rawOrder<0)return err('#NUM!');
 const n=Math.trunc(rawOrder),magnitude=Math.abs(x);
 if(!Number.isSafeInteger(n)||!Number.isFinite(x))return err('#NUM!');
 if((name==='BESSELK'||name==='BESSELY')&&x<=0)return err('#NUM!');
 if(x===0)return num(n===0?1:0);
 if(n>32||magnitude>100||magnitude<.01)return unknown();
 let result:number;
 if(name==='BESSELI')result=series(magnitude,n,true,tick);
 else if(name==='BESSELJ'){
  result=magnitude<=12||n>=magnitude?series(magnitude,n,false,tick):NaN;
  if(!Number.isFinite(result)){
   result=integrate(t=>Math.cos(magnitude*Math.sin(t)-n*t),0,Math.PI,tick)/Math.PI;
   if(Math.abs(result)<1e-11)return unknown();
  }
 }else if(name==='BESSELK')result=tail(x,n,true,tick);
 else{
  const first=integrate(t=>Math.sin(x*Math.sin(t)-n*t),0,Math.PI,tick),second=tail(x,n,false,tick);
  result=(first-second)/Math.PI;
  if(Math.abs(result)<1e-11*Math.max(1,Math.abs(first),Math.abs(second)))return unknown();
 }
 if(x<0&&n%2)result=-result;
 return num(result);
}
