// SPDX-License-Identifier: MIT
/** Streaming binary64 kernels. Power-of-two normalization avoids overflow in
 * intermediate sums/squares; centering at the first observation preserves
 * representable small differences in large-offset samples. All state is O(1).
 * This improves numerical stability, not a claim of exact Excel parity. */
export function scalePow2(value:number,exponent:number):number{
 if(value===0||!Number.isFinite(value))return value;
 while(exponent>1023){value*=2**1023;exponent-=1023;}
 while(exponent< -1022){value*=2**-1022;exponent+=1022;}
 return value*2**exponent;
}
class BinaryScale{
 exponent=0;factor=1;#active=false;
 update(value:number):number{
  const a=Math.abs(value);
  if(a===0||this.#active&&a<this.factor*2)return 1;
  const exponent=Math.min(1023,Math.floor(Math.log2(a)));
  if(this.#active&&exponent<=this.exponent)return 1;
  const ratio=this.#active?2**(this.exponent-exponent):0;
  this.#active=true;this.exponent=exponent;this.factor=2**exponent;return ratio;
 }
}
const bits=new DataView(new ArrayBuffer(8));
/** Exact accumulator in units of the smallest binary64 subnormal (2^-1074).
 * The integer has a fixed binary64 exponent span plus log2(input count).
 * Round once, nearest-even, after optional division for the mean. No tiny
 * residual is discarded when enormous opposite-sign terms cancel. */
export class StableSum{
 #units=0n;#invalid=false;
 add(value:number):void{
  if(!Number.isFinite(value)){this.#invalid=true;return;}
  if(value===0)return;
  bits.setFloat64(0,value,false);
  const hi=bits.getUint32(0,false),lo=bits.getUint32(4,false);
  const e=(hi>>>20)&0x7ff;
  const mantissa=(BigInt(hi&0xfffff)<<32n)|BigInt(lo)|(e?1n<<52n:0n);
  const units=mantissa<<BigInt(e?e-1:0);
  this.#units+=(hi>>>31)?-units:units;
 }
 /** Round an exact integer multiple of 2^-1074 divided by count and
  * optionally scaled by 2^-scaleExponent. This also supports subtracting
  * two exact sample means before rounding either mean separately. */
 static #round(units:bigint,d:bigint,scaleExponent:number):number{
  if(units===0n)return 0;
  const negative=units<0n,a=negative?-units:units;
  let exponent=a.toString(2).length-d.toString(2).length;
  if(exponent>=0?a<(d<<BigInt(exponent)):(a<<BigInt(-exponent))<d)exponent--;
  const shift=Math.max(scaleExponent,exponent-52),den=shift>=0?d<<BigInt(shift):d,numerator=shift>=0?a:a<<BigInt(-shift);
  let q=numerator/den;const twice=2n*(numerator%den);
  if(twice>den||twice===den&&(q&1n)===1n)q++;
  const result=Number(q)*2**(shift-1074-scaleExponent);
  return negative?-result:result;
 }
 #result(count:number):number{
  if(this.#invalid||!Number.isSafeInteger(count)||count<1)return NaN;
  return StableSum.#round(this.#units,BigInt(count),0);
 }
 differenceOfMeans(other:StableSum,leftCount:number,rightCount:number,scaleExponent=0):number{
  if(this.#invalid||other.#invalid||leftCount<1||rightCount<1)return NaN;
  const l=BigInt(leftCount),r=BigInt(rightCount);
  return StableSum.#round(this.#units*r-other.#units*l,l*r,scaleExponent);
 }
 logAbsDifferenceOfMeans(other:StableSum,leftCount:number,rightCount:number):number{
  if(this.#invalid||other.#invalid||leftCount<1||rightCount<1)return NaN;
  const l=BigInt(leftCount),r=BigInt(rightCount),u=this.#units*r-other.#units*l;
  if(u===0n)return -Infinity;
  const a=u<0n?-u:u,shift=Math.max(0,a.toString(2).length-53);
  return Math.log(Number(a>>BigInt(shift)))+(shift-1074)*Math.LN2-Math.log(leftCount)-Math.log(rightCount);
 }
 get value():number{return this.#result(1);}
 mean(count:number):number{return this.#result(count);}
}
export class StableMoments{
 readonly #scale=new BinaryScale();readonly #sum=new StableSum();
 #origin=0;#offsetMean=0;#count=0;#m2=0;
 get count():number{return this.#count;}
 get exponent():number{return this.#scale.exponent;}
 get normalizedM2():number{return Math.max(0,this.#m2);}
 get sum():number{return this.#sum.value;}
 get mean():number{return this.#count?this.#sum.mean(this.#count):0;}
 meanDifferenceAt(other:StableMoments,exponent:number):number{return this.#sum.differenceOfMeans(other.#sum,this.count,other.count,exponent);}
 logAbsMeanDifference(other:StableMoments):number{return this.#sum.logAbsDifferenceOfMeans(other.#sum,this.count,other.count);}
 logDeviation(denominator:number):number{return this.exponent*Math.LN2+.5*Math.log(this.normalizedM2/denominator);}

 /** Return the rescale factor and pre-/post-update centered differences for
  * paired online covariance. These differences share the current exponent. */
 add(value:number):{ratio:number;delta:number;remaining:number}{
  if(!this.#count)this.#origin=value;
  const ratio=this.#scale.update(value);
  if(ratio!==1){this.#offsetMean*=ratio;this.#m2*=ratio*ratio;}
  const x=value/this.#scale.factor-this.#origin/this.#scale.factor;
  const delta=x-this.#offsetMean;
  this.#offsetMean+=delta/++this.#count;
  const remaining=x-this.#offsetMean;
  this.#m2+=delta*remaining;
  this.#sum.add(value);
  return {ratio,delta,remaining};
 }
 /** Centered coordinate, normalized to avoid intermediate overflow. */
 centered(value:number):number{
  return (value/this.#scale.factor-this.#origin/this.#scale.factor)-this.#offsetMean;
 }
 fromCentered(offset:number):number{
  return scalePow2(this.#origin/this.#scale.factor+(this.#offsetMean+offset),this.exponent);
 }
 restore(value:number):number{return scalePow2(value,this.exponent);}
 variance(denominator:number):number{return scalePow2(this.normalizedM2/denominator,2*this.exponent);}
 deviation(denominator:number):number{return this.restore(Math.sqrt(this.normalizedM2/denominator));}
}
export class StablePairedMoments{
 readonly x=new StableMoments();readonly y=new StableMoments();#cross=0;
 get count():number{return this.x.count;}
 add(x:number,y:number):void{
  const a=this.x.add(x),b=this.y.add(y);
  this.#cross=this.#cross*a.ratio*b.ratio+a.delta*b.remaining;
 }
 get normalizedSlope():number{return this.#cross/this.x.normalizedM2;}
 get slope():number{return scalePow2(this.normalizedSlope,this.y.exponent-this.x.exponent);}
 covariance(denominator:number):number{return scalePow2(this.#cross/denominator,this.x.exponent+this.y.exponent);}
 correlation():number{return Math.max(-1,Math.min(1,this.#cross/Math.sqrt(this.x.normalizedM2)/Math.sqrt(this.y.normalizedM2)));}
 predict(value:number):number{const slope=this.normalizedSlope;return slope===0?this.y.mean:this.y.fromCentered(slope*this.x.centered(value));}
}
/** Linear interpolation between finite endpoints. Avoid overflow in b-a
 * for opposite-sign endpoints and preserve exact endpoint selection. */
export function interpolate(a:number,b:number,t:number):number{
 if(t===0||a===b)return a;if(t===1)return b;
 return (a<0)!==(b<0)?a*(1-t)+b*t:a+(b-a)*t;
}

