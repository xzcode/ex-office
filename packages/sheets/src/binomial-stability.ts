// SPDX-License-Identifier: MIT
/** Mode-centered binomial recurrence with independently accumulated tails.
 * The inverse must compare a CDF jump to alpha, not alpha minus a fixed
 * tolerance. Resolve bounded ambiguous jumps in exact binary64 arithmetic. */
import {StableSum} from './numerical-stability.js';
type Tick=()=>void;
const bits=new DataView(new ArrayBuffer(8));
function fraction(x:number):{n:bigint;shift:number}{
 if(x===0)return {n:0n,shift:0};
 bits.setFloat64(0,x,false);const h=bits.getUint32(0,false),l=bits.getUint32(4,false),e=(h>>>20)&2047;
 let n=(BigInt(h&0xfffff)<<32n)|BigInt(l)|(e?1n<<52n:0n),shift=e?1075-e:1074;
 while(shift>0&&(n&1n)===0n){n>>=1n;shift--;}
 return {n,shift};
}
/** Exact comparison for bounded ambiguous jumps. All operands
 * are the actual binary64 inputs, not decimal approximations. */
function exactCdfAtLeast(k:number,n:number,p:number,alpha:number,tick:Tick):boolean|undefined{
 if(k<0)return false;if(k>=n)return true;
 const r=fraction(p),a=fraction(alpha);
 if(r.shift*n>32768)return undefined;
 const den=1n<<BigInt(r.shift),q=den-r.n;
 if(q===0n)return false;if(r.n===0n)return true;
 let term=q**BigInt(n),sum=term;
 for(let i=0;i<k;i++){tick();term=term*BigInt(n-i)*r.n/(BigInt(i+1)*q);sum+=term;}
 return (sum<<BigInt(a.shift))>=(a.n<<BigInt(r.shift*n));
}
export class BinomialWeights{
 readonly #weights:Float64Array;readonly #total:number;
 constructor(readonly n:number,readonly p:number,readonly tick:Tick){
  const w=new Float64Array(n+1),mode=Math.min(n,Math.floor((n+1)*p)),q=1-p,sum=new StableSum();
  w[mode]=1;sum.add(1);
  for(let i=mode;i>0;i--){tick();w[i-1]=w[i]!* ((i/(n-i+1))*(q/p));sum.add(w[i-1]!);}
  for(let i=mode;i<n;i++){tick();w[i+1]=w[i]!* (((n-i)/(i+1))*(p/q));sum.add(w[i+1]!);}
  this.#weights=w;this.#total=sum.value;
 }
 mass(k:number):number{return this.#weights[k]!/this.#total;}
 tail(k:number,right:boolean):number{
  const sum=new StableSum(),w=this.#weights;
  // right: P(X>k), left: P(X<=k).
  const a=right?k+1:0,b=right?this.n:k;
  for(let i=a;i<=b;i++){this.tick();sum.add(w[i]!);}
  return sum.value/this.#total;
 }
 cdf(k:number):number{
  if(k===this.n)return 1;
  return k<this.n*this.p?this.tail(k,false):1-this.tail(k,true);
 }
 inverse(alpha:number):number|undefined{
  if(this.p===.5&&alpha===.5)return Math.floor(this.n/2);
  let lo=0,hi=this.n;
  const right=alpha>.5,target=right?1-alpha:alpha;
  while(lo<hi){
   this.tick();const k=Math.floor((lo+hi)/2),value=this.tail(k,right);
   // Near a jump, recurrence rounding can change the comparison. Never
   // widen the probability by a fixed epsilon that erases small tails.
   const tolerance=16*Number.EPSILON*(this.n+1)*Math.max(target,value);
   let enough:boolean;
   if(Math.abs(value-target)<=tolerance){
    const exact=exactCdfAtLeast(k,this.n,this.p,alpha,this.tick);if(exact===undefined)return undefined;enough=exact;
   }else enough=right?value<target:value>target;
   if(enough)hi=k;else lo=k+1;
  }
  return lo;
 }
}

