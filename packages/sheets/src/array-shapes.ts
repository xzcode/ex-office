// SPDX-License-Identifier: MIT
// M35: original bounded rectangular transforms, independent of worksheet storage.
import {checkArraySize,createArray,type CalculationArray,type ArrayScalar} from './array-values.js';
type ErrorValue=Extract<ArrayScalar,{kind:'error'}>;
const error=(value:ErrorValue['value']):ErrorValue=>({kind:'error',value});
const at=(a:CalculationArray,r:number,c:number):ArrayScalar=>r<a.rows&&c<a.columns?a.values[r*a.columns+c]!:error('#N/A');
type Result=CalculationArray|ErrorValue;
type Tick=()=>void;

export function sliceArray(a:CalculationArray,rows:number|undefined,cols:number|undefined,drop:boolean,tick:Tick,max:number):Result{
 if(rows===0||cols===0)return error('#CALC!');
 const axis=(length:number,count:number|undefined):[number,number]=>{
  if(count===undefined)return [0,length];
  const amount=Math.min(length,Math.abs(count));
  return drop?[count>0?amount:0,length-amount]:[count<0?length-amount:0,amount];
 };
 const [r,height]=axis(a.rows,rows),[c,width]=axis(a.columns,cols);
 if(!height||!width)return error('#CALC!');
 return createArray(height,width,(i,j)=>at(a,r+i,c+j),tick,max);
}
export function stackArrays(arrays:readonly CalculationArray[],vertical:boolean,tick:Tick,max:number):CalculationArray{
 const rows=vertical?arrays.reduce((sum,a)=>sum+a.rows,0):Math.max(...arrays.map(a=>a.rows));
 const columns=vertical?Math.max(...arrays.map(a=>a.columns)):arrays.reduce((sum,a)=>sum+a.columns,0);
 checkArraySize(rows,columns,max);
 const values:ArrayScalar[]=[];
 const append=(a:CalculationArray,r:number,c:number)=>{tick();values.push(at(a,r,c));};
 if(vertical){for(const a of arrays)for(let r=0;r<a.rows;r++)for(let c=0;c<columns;c++)append(a,r,c);}
 else {for(let r=0;r<rows;r++)for(const a of arrays)for(let c=0;c<a.columns;c++)append(a,r,c);}
 return {rows,columns,values};
}
export function selectArray(a:CalculationArray,indices:readonly number[],rows:boolean,tick:Tick,max:number):Result{
 const size=rows?a.rows:a.columns,positions:number[]=[];
 for(const i of indices){tick();if(i===0||Math.abs(i)>size)return error('#VALUE!');positions.push(i<0?size+i:i-1);}
 return createArray(rows?positions.length:a.rows,rows?a.columns:positions.length,(r,c)=>at(a,rows?positions[r]!:r,rows?c:positions[c]!),tick,max);
}
export function expandArray(a:CalculationArray,rows:number,columns:number,pad:ArrayScalar,tick:Tick,max:number):Result{
 if(rows<a.rows||columns<a.columns)return error('#VALUE!');
 return createArray(rows,columns,(r,c)=>r<a.rows&&c<a.columns?at(a,r,c):pad,tick,max);
}
export function flattenArray(a:CalculationArray,asColumn:boolean,ignore:number,byColumn:boolean,tick:Tick,max:number):Result{
 if(ignore<0||ignore>3)return error('#VALUE!');
 const values:ArrayScalar[]=[];
 for(let i=0;i<a.values.length;i++){
  tick();const value=byColumn?at(a,i%a.rows,Math.floor(i/a.rows)):a.values[i]!;
  if(value.kind==='blank'&&(ignore&1)||value.kind==='error'&&(ignore&2))continue;
  values.push(value);
 }
 if(!values.length)return error('#CALC!');
 const rows=asColumn?values.length:1,columns=asColumn?1:values.length;
 checkArraySize(rows,columns,max);return {rows,columns,values};
}
export function wrapArray(a:CalculationArray,byColumns:boolean,count:number,pad:ArrayScalar,tick:Tick,max:number):Result{
 if(a.rows!==1&&a.columns!==1)return error('#VALUE!');
 if(count<1)return error('#NUM!');
 const width=Math.min(count,a.values.length),height=Math.ceil(a.values.length/width);
 return createArray(byColumns?width:height,byColumns?height:width,(r,c)=>a.values[byColumns?c*width+r:r*width+c]??pad,tick,max);
}
