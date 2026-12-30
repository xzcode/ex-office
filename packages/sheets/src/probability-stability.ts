// SPDX-License-Identifier: MIT
/** Direct normal tails and inverse tails. Work is bounded and charged to the
 * calculator. Inverse in log probability avoids underflow and cancellation. */
type Tick=()=>void;
const LOG_TWO=Math.LN2,LOG_SQRT_PI=.5*Math.log(Math.PI),LOG_SQRT_2PI=.5*Math.log(2*Math.PI);
function erfSmall(x:number,tick:Tick):number{
 const z=x*x;let term=x,sum=x;
 for(let k=1;k<=80;k++){tick();term*=-z/k;const add=term/(2*k+1);sum+=add;if(Math.abs(add)<=Math.abs(sum)*Number.EPSILON)break;}
 return 2*sum/Math.sqrt(Math.PI);
}
export function logErfcPositive(x:number,tick:Tick):number{
 if(x===0)return 0;if(x===Infinity||x>1e154)return -Infinity;
 const z=x*x;
 if(z<1.5)return Math.log1p(-erfSmall(x,tick));
 // Q(1/2,z) by modified Lentz; combine logarithms before exponentiation.
 let b=z+.5,c=1e300,d=1/b,h=d;
 for(let k=1;k<=200;k++){
  tick();const a=-k*(k-.5);b+=2;d=a*d+b;if(Math.abs(d)<1e-300)d=1e-300;
  c=b+a/c;if(Math.abs(c)<1e-300)c=1e-300;d=1/d;const delta=d*c;h*=delta;
  if(Math.abs(delta-1)<=4*Number.EPSILON)return -z+.5*Math.log(z)-LOG_SQRT_PI+Math.log(h);
 }
 return NaN;
}
export function erfc(x:number,tick:Tick):number{
 const q=Math.exp(logErfcPositive(Math.abs(x),tick));return x>=0?q:2-q;
}
export function erf(x:number,tick:Tick):number{
 if(Math.abs(x)<.75)return erfSmall(x,tick);
 return Math.sign(x)*-Math.expm1(logErfcPositive(Math.abs(x),tick));
}
/** Same-sign interval: subtract the small tails, not two rounded ones. */
export function erfInterval(a:number,b:number,tick:Tick):number{
 if(a===b)return 0;if(a>b)return -erfInterval(b,a,tick);
 if(b<=0)return erfInterval(-b,-a,tick);
 if(a<0||b<.75)return erf(b,tick)-erf(a,tick);
 const width=b-a;
 // A narrow interval is a well-conditioned local integral. Simpson's rule
 // over this restricted profile avoids subtracting nearly equal log tails.
 if(width*Math.max(1,b)<1e-4){
  const middle=a+width/2,base=Math.exp(-middle*middle);
  return (2/Math.sqrt(Math.PI))*width*base*(Math.exp((middle-a)*(middle+a))+4+Math.exp((middle-b)*(middle+b)))/6;
 }
 const u=logErfcPositive(a,tick),v=logErfcPositive(b,tick);
 return u===-Infinity?0:Math.exp(u)*-Math.expm1(v-u);
}
export function normalLogTail(x:number,tick:Tick):number{return logErfcPositive(x/Math.SQRT2,tick)-LOG_TWO;}
export function normalCdf(x:number,tick:Tick):number{
 const log=normalLogTail(Math.abs(x),tick);return x<=0?Math.exp(log):-Math.expm1(log);
}
export function standardDifference(a:number,b:number,scale:number):number{
 const delta=a-b;return Number.isFinite(delta)?delta/scale:a/scale-b/scale;
}
export function normalDensity(z:number,scale=1):number{
 return Math.exp(-z*z/2-LOG_SQRT_2PI-Math.log(scale));
}
/** Nonnegative quantile for a lower-tail probability <= 1/2 in log form.
 * Near the center solve erf directly, avoiding a rounded-to-half CDF. */
export function normalInverseLogTail(logp:number,tick:Tick):number{
 if(logp===-LOG_TWO)return 0;
 if(logp> -LOG_TWO||!Number.isFinite(logp))return NaN;
 const central=logp>Math.log(.25),target=central?-Math.expm1(logp+LOG_TWO):0;
 let lo=0,hi=central?1:Math.max(1,Math.sqrt(-2*logp));
 for(let i=0;i<160;i++){
  tick();const mid=lo+(hi-lo)/2;
  if(mid===lo||mid===hi||hi-lo<=4*Number.EPSILON*Math.max(Number.MIN_VALUE,mid))return mid;
  const before=central?erfSmall(mid/Math.SQRT2,tick)<target:normalLogTail(mid,tick)>logp;
  if(before)lo=mid;else hi=mid;
 }
 return NaN;
}
export function invNormal(p:number,tick:Tick):number{
 if(p===.5)return 0;
 const tail=Math.min(p,1-p);
 // 1-2p near the median is exact in binary64; taking log then adding log2
 // can lose the last bit. Solve the small central probability directly.
 if(tail>.25){
  const target=1-2*tail;let lo=0,hi=1;
  for(let i=0;i<160;i++){tick();const mid=lo+(hi-lo)/2;if(mid===lo||mid===hi||hi-lo<=4*Number.EPSILON*Math.max(Number.MIN_VALUE,mid))return p<.5?-mid:mid;
   if(erfSmall(mid/Math.SQRT2,tick)<target)lo=mid;else hi=mid;}
  return NaN;
 }
 const x=normalInverseLogTail(Math.log(tail),tick);return p<.5?-x:x;
}

