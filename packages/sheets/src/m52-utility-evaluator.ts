// SPDX-License-Identifier: MIT
import {StableMoments,interpolate} from './numerical-stability.js';
import {roundDecimal} from './decimal-stability.js';
import type {CellValue} from '@office-ex/core';
import {checkArraySize,type CalculationArray} from './array-values.js';
import {numberFormatter} from './intl-cache.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type ErrorValue=Extract<Scalar,{kind:'error'}>;
type Unsupported={kind:'unsupported'};
type Result=Scalar|Unsupported;
type Tick=()=>void;
const err=(value:ErrorValue['value']):ErrorValue=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const unknown=():Unsupported=>({kind:'unsupported'});
const str=(value:string):Scalar=>value.length<=32767?{kind:'string',value}:err('#VALUE!');
export function aggregateValues(code:number,values:readonly Scalar[],ignoreErrors:boolean,k:number|undefined,tick:Tick):Result{
 let count=0,nonblank=0,min=Infinity,max=-Infinity,product=1;const moments=new StableMoments();
 const ordered:number[]=[];
 for(const v of values){
  tick();if(v.kind==='error'){
   if(ignoreErrors)continue;
   if(code===2)continue;if(code===3){nonblank++;continue;}return v;
  }
  if(v.kind!=='blank')nonblank++;
  if(v.kind!=='number')continue;
  count++;if([1,7,8,9,10,11].includes(code))moments.add(v.value);
  min=Math.min(min,v.value);max=Math.max(max,v.value);product*=v.value;
  if(code>=12)ordered.push(v.value);
 }
 switch(code){
 case 1:return count?num(moments.mean):err('#DIV/0!');
 case 2:return num(count);
 case 3:return num(nonblank);
 case 4:return num(count?max:0);
 case 5:return num(count?min:0);
 case 6:return num(count?product:0);
 case 7:return count>1?num(moments.deviation(count-1)):err('#DIV/0!');
 case 8:return count?num(moments.deviation(count)):err('#DIV/0!');
 case 9:return num(moments.sum);
 case 10:return count>1?num(moments.variance(count-1)):err('#DIV/0!');
 case 11:return count?num(moments.variance(count)):err('#DIV/0!');
 }
 if(!count)return err('#NUM!');
 if(code===13){
  const counts=new Map<number,number>();let best=1;
  for(const v of ordered){tick();const n=(counts.get(v)??0)+1;counts.set(v,n);best=Math.max(best,n);}
  if(best===1)return err('#N/A');
  for(const v of ordered){tick();if(counts.get(v)===best)return num(v);}
  return err('#N/A');
 }
 ordered.sort((a,b)=>{tick();return a-b;});
 if(code===12){const h=(count-1)/2;return num(interpolate(ordered[Math.floor(h)]!,ordered[Math.ceil(h)]!,h-Math.floor(h)));}
 if(k===undefined)return err('#VALUE!');
 if(code===14||code===15){const rank=Math.trunc(k);if(rank<1||rank>count)return err('#NUM!');return num(ordered[code===14?count-rank:rank-1]!);}
 const exclusive=code===18||code===19,quart=code===17||code===19;
 const p=quart?Math.trunc(k)/4:k;
 if(p<0||p>1||exclusive&&(p===0||p===1))return err('#NUM!');
 const rank=exclusive?(count+1)*p-1:(count-1)*p;
 if(rank<0||rank>count-1)return err('#NUM!');
 const lo=Math.floor(rank),hi=Math.ceil(rank);
 return num(interpolate(ordered[lo]!,ordered[hi]!,rank-lo));
}
export function lookupUtility(target:Scalar,keys:CalculationArray,results:CalculationArray|undefined,tick:Tick):Result{
 if(target.kind==='error')return target;
 if(target.kind!=='number'&&target.kind!=='string'&&target.kind!=='boolean')return unknown();
 const across=keys.columns>keys.rows,vector=keys.rows===1||keys.columns===1;
 if(results&&(!vector||results.rows>1&&results.columns>1))return err('#N/A');
 const length=vector?keys.values.length:across?keys.columns:keys.rows;
 if(results&&results.values.length!==length)return err('#N/A');
 // Admit only contiguous, monotonically sorted homogeneous search keys.
 // No guessed result for unsorted or mixed-type Excel legacy lookups.
 const compare=(a:Scalar,b:Scalar):number=>{
  if(a.kind==='number'&&b.kind==='number')return a.value-b.value;
  if(a.kind==='boolean'&&b.kind==='boolean')return Number(a.value)-Number(b.value);
  if(a.kind==='string'&&b.kind==='string'){
   const x=a.value.toUpperCase(),y=b.value.toUpperCase();return x===y?0:x<y?-1:1;
  }return NaN;
 };
 let best=-1,previous:Scalar|undefined;
 for(let i=0;i<length;i++){
  tick();const key=keys.values[vector||across?i:i*keys.columns]!;
  if(key.kind==='error')return unknown();
  if(key.kind!==target.kind||key.kind==='string'&&!/^[\x20-\x7e]*$/.test(key.value)||target.kind==='string'&&!/^[\x20-\x7e]*$/.test(target.value))return unknown();
  if(previous&&compare(previous,key)>0)return unknown();
  previous=key;if(compare(key,target)<=0)best=i;
 }
 if(best<0)return err('#N/A');
 const out=results?results.values[best]!:keys.values[vector?best:across?(keys.rows-1)*keys.columns+best:best*keys.columns+keys.columns-1]!;
 return out.kind==='blank'?num(0):out;
}
const text=(v:Scalar)=>v.kind==='blank'?'':v.kind==='boolean'?(v.value?'TRUE':'FALSE'):String(v.value);
export function splitText(source:Scalar,columns:CalculationArray|undefined,rows:CalculationArray|undefined,ignore:boolean,insensitive:boolean,pad:Scalar,tick:Tick,limit:number):CalculationArray|ErrorValue|Unsupported{
 if(source.kind==='error')return source;
 if(!columns&&!rows)return err('#VALUE!');
 const delimiters:{value:string;row:boolean}[]=[];
 for(const [g,row]of [[columns,false],[rows,true]] as const){
  if(!g)continue;
  if(g.values.length>64)return unknown();
  for(const v of g.values){
   tick();if(v.kind==='error')return v;if(v.kind!=='string'||v.value==='')return err('#VALUE!');
   const value=insensitive?v.value.toUpperCase():v.value;
   if(value.length!==v.value.length)return unknown();delimiters.push({value,row});
  }
 }
 const original=text(source),search=insensitive?original.toUpperCase():original;
 if(search.length!==original.length)return unknown();
 // Overlapping column/row delimiters and prefix precedence have
 // Excel-specific edge cases. Keep those ambiguous profiles protected.
 for(let i=0;i<delimiters.length;i++)for(let j=i+1;j<delimiters.length;j++){
  tick();if(delimiters[i]!.value.startsWith(delimiters[j]!.value)||delimiters[j]!.value.startsWith(delimiters[i]!.value))return unknown();
 }
 let result:Scalar[][]=[],line:Scalar[]=[],start=0,index=0,total=0;
 const add=(end:number)=>{const value=original.slice(start,end);if(value!==''||!ignore){tick();line.push(str(value));if(++total>limit)return false;}return true;};
 while(index<search.length){
  tick();let found:typeof delimiters[number]|undefined;
  for(const d of delimiters){tick();if(search.startsWith(d.value,index)){found=d;break;}}
  if(!found){index++;continue;}
  if(!add(index))return unknown();
  if(found.row){if(line.length||!ignore)result.push(line);line=[];}
  index+=found.value.length;start=index;
 }
 if(!add(original.length))return unknown();
 if(line.length||!ignore)result.push(line);
 if(!result.length)return err('#CALC!');
 let width=0;for(const r of result){tick();width=Math.max(width,r.length);}
 if(!width)return err('#CALC!');
 checkArraySize(result.length,width,limit);
 const values:Scalar[]=[];for(const r of result)for(let c=0;c<width;c++){tick();values.push(r[c]??pad);}
 return {rows:result.length,columns:width,values};
}
export function dollarText(value:number,places:number):Result{
 const digits=Math.trunc(places);if(digits>20||digits< -15||Math.abs(value)>=1e21)return unknown();
 const precision=Math.max(0,digits);
 const rounded=digits<0?roundDecimal(Math.abs(value),digits):Math.abs(value);
 // Deterministic canonical-US text, not the UI region's currency.
 const formatted=numberFormatter('en-US',{style:'currency',currency:'USD',minimumFractionDigits:precision,maximumFractionDigits:precision}).format(rounded);
 return str(value<0&&rounded!==0?'('+formatted+')':formatted);
}
