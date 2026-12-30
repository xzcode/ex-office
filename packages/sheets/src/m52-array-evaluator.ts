// SPDX-License-Identifier: MIT
/** Original matrix and regression kernels; bounded work and explicit
 * protection for ill-conditioned/rank-deficient profiles. */
import {StableMoments,StableSum,scalePow2} from './numerical-stability.js';
import type {CellValue} from '@office-ex/core';
import {checkArraySize,type CalculationArray} from './array-values.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Err=Extract<Scalar,{kind:'error'}>;
type Tick=()=>void;
type Unsupported={kind:'unsupported'};
type Result=CalculationArray|Scalar|Unsupported;
const err=(value:Err['value']):Err=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const unsupported=():Unsupported=>({kind:'unsupported'});
const MAX_MATRIX=128,MAX_OBSERVATIONS=10000,MAX_PREDICTORS=16;
function numeric(a:CalculationArray,ignore=false,tick:Tick):number[]|Err{
 const result:number[]=[];
 for(const v of a.values){tick();if(v.kind==='error')return v;if(v.kind==='number')result.push(v.value);else if(!ignore)return err('#VALUE!');}
 return result;
}
function flag(a:CalculationArray|undefined,fallback:boolean):boolean|Err{
 if(!a)return fallback;
 if(a.values.length!==1)return err('#VALUE!');
 const v=a.values[0]!;
 if(v.kind==='error')return v;
 if(v.kind==='boolean')return v.value;
 if(v.kind==='number')return v.value!==0;
 if(v.kind==='blank')return false;
 if(/^true$/i.test(v.value))return true;if(/^false$/i.test(v.value))return false;
 return err('#VALUE!');
}
function array(rows:number,columns:number,values:number[],max:number):CalculationArray{
 checkArraySize(rows,columns,max);return {rows,columns,values:values.map(num)};
}
function matrix(name:string,args:readonly (CalculationArray|undefined)[],tick:Tick,max:number):Result{
 const a=args[0]!;
 if(name==='MUNIT'){
  if(a.values.length!==1)return err('#VALUE!');
  const x=numeric(a,false,tick);if(!Array.isArray(x))return x;
  const n=Math.trunc(x[0]!);if(n<1)return err('#VALUE!');if(n>MAX_MATRIX)return unsupported();
  checkArraySize(n,n,max);const out:number[]=[];
  for(let r=0;r<n;r++)for(let c=0;c<n;c++){tick();out.push(r===c?1:0);}return array(n,n,out,max);
 }
 const x=numeric(a,false,tick);if(!Array.isArray(x))return x;
 if(name==='MMULT'){
  const b=args[1]!,y=numeric(b,false,tick);if(!Array.isArray(y))return y;
  if(a.columns!==b.rows)return err('#VALUE!');
  if(Math.max(a.rows,a.columns,b.columns)>MAX_MATRIX)return unsupported();
  checkArraySize(a.rows,b.columns,max);const out:number[]=[];
  for(let i=0;i<a.rows;i++)for(let j=0;j<b.columns;j++){
   const sum=new StableSum();for(let k=0;k<a.columns;k++){tick();sum.add(x[i*a.columns+k]!*y[k*b.columns+j]!);}
   if(!Number.isFinite(sum.value))return err('#NUM!');out.push(sum.value);
  }return array(a.rows,b.columns,out,max);
 }
 if(a.rows!==a.columns)return err('#VALUE!');
 const n=a.rows;if(n>MAX_MATRIX)return unsupported();
 const scale=Math.max(...x.map(Math.abs));
 if(scale===0)return name==='MDETERM'?num(0):err('#NUM!');
 // Scale the matrix before elimination; pivot on the largest available
 // absolute column entry. Near-zero nonzero pivots stay protected.
 const width=name==='MINVERSE'?2*n:n;
 const work=Array.from({length:n},(_,r)=>Array.from({length:width},(_,c)=>{tick();return c<n?x[r*n+c]!/scale:c-n===r?1:0;}));
 let determinant=1,sign=1;
 for(let k=0;k<n;k++){
  let p=k;for(let r=k+1;r<n;r++){tick();if(Math.abs(work[r]![k]!)>Math.abs(work[p]![k]!))p=r;}
  if(work[p]![k]===0)return name==='MDETERM'?num(0):err('#NUM!');
  if(Math.abs(work[p]![k]!)<Number.EPSILON*n*8)return unsupported();
  if(p!==k){[work[k],work[p]]=[work[p]!,work[k]!];sign=-sign;}
  const pivot=work[k]![k]!;determinant*=pivot;
  if(name==='MINVERSE'){
   for(let c=0;c<width;c++){tick();work[k]![c]!/=pivot;}
   for(let r=0;r<n;r++)if(r!==k){const f=work[r]![k]!;if(f===0)continue;for(let c=0;c<width;c++){tick();work[r]![c]!-=f*work[k]![c]!;}work[r]![k]=0;}
  }else{
   for(let r=k+1;r<n;r++){const f=work[r]![k]!/pivot;for(let c=k+1;c<n;c++){tick();work[r]![c]!-=f*work[k]![c]!;}work[r]![k]=0;}
  }
 }
 if(name==='MDETERM'){
  // Protect overflow/underflow profiles. The ordinary product retains
  // exact small integer results.
  const power=scale**n,product=sign*determinant*power;
  if(determinant===0||power===0||!Number.isFinite(power)||!Number.isFinite(product))return unsupported();
  const nearest=Math.round(product);
  return num(Math.abs(product-nearest)<=Math.abs(product)*Number.EPSILON*8?nearest:product);
 }
 const out=work.flatMap(row=>row.slice(n).map(v=>v/scale));
 if(out.some(v=>!Number.isFinite(v)))return err('#NUM!');
 return array(n,n,out,max);
}
function frequency(args:readonly (CalculationArray|undefined)[],tick:Tick,max:number):Result{
 const data=numeric(args[0]!,true,tick),bins=numeric(args[1]!,true,tick);
 if(!Array.isArray(data))return data;if(!Array.isArray(bins))return bins;
 checkArraySize(bins.length+1,1,max);
 // The strictly ascending bin profile has unambiguous interval and
 // output-order semantics. Unsorted/duplicate bins need separate reference tests.
 for(let i=1;i<bins.length;i++){tick();if(bins[i]!<=bins[i-1]!)return unsupported();}
 const counts=Array<number>(bins.length+1).fill(0);
 for(const v of data){tick();let lo=0,hi=bins.length;while(lo<hi){tick();const mid=(lo+hi)>>>1;if(v<=bins[mid]!)hi=mid;else lo=mid+1;}counts[lo]!++;}
 return array(counts.length,1,counts,max);
}
function regression(name:string,args:readonly (CalculationArray|undefined)[],tick:Tick,max:number):Result{
 const yGrid=args[0]!,source=numeric(yGrid,false,tick);if(!Array.isArray(source))return source;
 const n=source.length;if(n<1)return err('#N/A');if(n>MAX_OBSERVATIONS)return unsupported();
 const exponential=name==='LOGEST'||name==='GROWTH',predict=name==='TREND'||name==='GROWTH';
 const constant=flag(args[predict?3:2],true);if(typeof constant!=='boolean')return constant;
 const statistics=predict?false:flag(args[3],false);if(typeof statistics!=='boolean')return statistics;
 if(exponential&&source.some(v=>v<=0))return err('#NUM!');
 const y=source.map(v=>exponential?Math.log(v):v);
 let p=1,orientation:'same'|'row'|'column'='same',xGrid=args[1],raw:number[][];
 if(!xGrid)raw=[Array.from({length:n},(_,i)=>i+1)];
 else{
  const x=numeric(xGrid,false,tick);if(!Array.isArray(x))return x;
  if(xGrid.rows===yGrid.rows&&xGrid.columns===yGrid.columns)raw=[x];
  else if(yGrid.columns===1&&xGrid.rows===n){orientation='column';p=xGrid.columns;if(p>MAX_PREDICTORS)return unsupported();raw=Array.from({length:p},(_,c)=>Array.from({length:n},(_,r)=>{tick();return x[r*p+c]!;}));}
  else if(yGrid.rows===1&&xGrid.columns===n){orientation='row';p=xGrid.rows;if(p>MAX_PREDICTORS)return unsupported();raw=Array.from({length:p},(_,r)=>x.slice(r*n,(r+1)*n));}
  else return err('#REF!');
 }
 if(p>MAX_PREDICTORS)return unsupported();
 const df=n-p-Number(constant);if(df<0)return unsupported();
 const model=(values:number[])=>{
  const m=new StableMoments();for(const v of values){tick();m.add(v);}return m;
 };
 const yModel=model(y),xModels=raw.map(model);
 const coordinate=(m:StableMoments,v:number)=>constant?m.centered(v):scalePow2(v,-m.exponent);
 const centeredY=y.map(v=>{tick();return coordinate(yModel,v);}),scales:number[]=[],columns:number[][]=[];
 const coordinates=raw.map((v,j)=>v.map(x=>{tick();return coordinate(xModels[j]!,x);}));
 for(let j=0;j<p;j++){
  const c=coordinates[j]!;let scale=0;for(const v of c){tick();scale=Math.max(scale,Math.abs(v));}
  if(scale===0||!Number.isFinite(scale))return unsupported();scales.push(scale);columns.push(c.map(v=>{tick();return v/scale;}));
 }
 // Reorthogonalized modified Gram-Schmidt QR on centered and scaled X.
 // Rank-deficient/collinear cases are explicitly unsupported pending
 // Excel's column-selection policy, rather than inverting X'X.
 const q:number[][]=[],r=Array.from({length:p},()=>Array<number>(p).fill(0));
 const dot=(a:number[],b:number[])=>{let sum=0,c=0;for(let i=0;i<a.length;i++){tick();const v=a[i]!*b[i]!,next=sum+v;c+=Math.abs(sum)>=Math.abs(v)?(sum-next)+v:(v-next)+sum;sum=next;}return sum+c;};
 for(let j=0;j<p;j++){
  const v=columns[j]!.slice();
  for(let pass=0;pass<2;pass++)for(let k=0;k<j;k++){
   const f=dot(q[k]!,v);r[k]![j]!+=f;for(let i=0;i<n;i++){tick();v[i]!-=f*q[k]![i]!;}
  }
  const norm=Math.sqrt(dot(v,v));if(!Number.isFinite(norm)||norm<=1e-12*Math.sqrt(n))return unsupported();
  r[j]![j]=norm;q.push(v.map(x=>x/norm));
 }
 const solve=(rhs:number[])=>{const b=rhs.slice();for(let j=p-1;j>=0;j--){for(let k=j+1;k<p;k++){tick();b[j]!-=r[j]![k]!*b[k]!;}b[j]!/=r[j]![j]!;}return b;};
 const normalizedBeta=solve(q.map(v=>dot(v,centeredY))).map((v,j)=>v/scales[j]!);
 const beta=normalizedBeta.map((v,j)=>scalePow2(v,yModel.exponent-xModels[j]!.exponent));
 const predictCentered=(v:number[])=>dot(normalizedBeta,v.map((x,j)=>coordinate(xModels[j]!,x)));
 // Predict from centered coordinates, never by adding an enormous
 // intercept to an almost-cancelling raw feature product.
 const fitted=(v:number[])=>constant?yModel.fromCentered(predictCentered(v)):yModel.restore(predictCentered(v));
 const intercept=constant?fitted(Array(p).fill(0)):0;
 if(normalizedBeta.some(v=>!Number.isFinite(v)))return unsupported();
 if(!predict&&(!Number.isFinite(intercept)||beta.some(v=>!Number.isFinite(v))))return unsupported();
 if(predict){
  const next=args[2];let rows=yGrid.rows,cols=yGrid.columns,features:number[][];
  if(!next)features=Array.from({length:n},(_,i)=>raw.map(v=>v[i]!));
  else{
   const x=numeric(next,false,tick);if(!Array.isArray(x))return x;
   if(p===1){rows=next.rows;cols=next.columns;features=x.map(v=>[v]);}
   else if(orientation==='column'&&next.columns===p){rows=next.rows;cols=1;features=Array.from({length:rows},(_,i)=>x.slice(i*p,(i+1)*p));}
   else if(orientation==='row'&&next.rows===p){rows=1;cols=next.columns;features=Array.from({length:cols},(_,i)=>Array.from({length:p},(_,j)=>{tick();return x[j*cols+i]!;}));}
   else return err('#REF!');
  }
  checkArraySize(rows,cols,max);const values=features.map(v=>{tick();const z=fitted(v);return exponential?Math.exp(z):z;});
  if(values.some(v=>!Number.isFinite(v)))return err('#NUM!');
  return array(rows,cols,values,max);
 }
 const coefficients=[...beta.slice().reverse(),intercept].map(v=>exponential?Math.exp(v):v);
 if(coefficients.some(v=>!Number.isFinite(v)))return err('#NUM!');
 if(!statistics)return array(1,p+1,coefficients,max);
 // Regression statistics on the fitted linear (or log-linear) scale.
 // Perfect fits and zero residual degrees of freedom require reference
 // comparison of Excel's special error cells; protect that profile.
 if(df<=0)return unsupported();
 const residualSquares=new StableSum(),totalSquares=new StableSum();
 for(let i=0;i<n;i++){tick();const observed=centeredY[i]!,fit=dot(normalizedBeta,coordinates.map(v=>v[i]!));residualSquares.add((observed-fit)**2);totalSquares.add(observed**2);}
 const sse=residualSquares.value,sst=totalSquares.value;
 if(!Number.isFinite(sse)||!Number.isFinite(sst)||sst<=0||sse<=sst*Number.EPSILON**2*64||sse>sst*(1+1e-10))return unsupported();
 const ssr=Math.max(0,sst-sse),mse=sse/df,rootMse=Math.sqrt(mse),sey=yModel.restore(rootMse),f=(ssr/p)/mse;
 // QR covariance diagonal in scaled coordinates; restore physical units
 // after the square root. All residuals are formed on the normalized scale.
 const inverse=Array.from({length:p},(_,j)=>solve(Array.from({length:p},(_,i)=>i===j?1:0)));
 const se=beta.map((_,j)=>scalePow2(rootMse*Math.hypot(...inverse.map(v=>v[j]!))/scales[j]!,yModel.exponent-xModels[j]!.exponent));
 const xMeans=xModels.map((x,j)=>-x.centered(0)/scales[j]!);
 const iv=constant?yModel.restore(rootMse*Math.hypot(1/Math.sqrt(n),...inverse.map(v=>dot(v,xMeans)))):0;
 const physicalSsr=scalePow2(ssr,2*yModel.exponent),physicalSse=scalePow2(sse,2*yModel.exponent);
 if(!Number.isFinite(physicalSsr)||!Number.isFinite(physicalSse))return unsupported();
 const values:Scalar[]=[...coefficients.map(num),...se.reverse().map(num),constant?num(iv):err('#N/A')];
 for(const pair of [[1-sse/sst,sey],[f,df],[physicalSsr,physicalSse]]){
  values.push(num(pair[0]!),num(pair[1]!));for(let j=2;j<p+1;j++){tick();values.push(err('#N/A'));}
 }
 checkArraySize(5,p+1,max);return {rows:5,columns:p+1,values};
}
export function evaluateM52Array(name:string,args:readonly (CalculationArray|undefined)[],tick:Tick,max:number):Result{
 if(['MDETERM','MINVERSE','MMULT','MUNIT'].includes(name))return matrix(name,args,tick,max);
 if(name==='FREQUENCY')return frequency(args,tick,max);
 return regression(name,args,tick,max);
}
