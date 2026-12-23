/** Original dynamic-array transforms, independent of workbook storage.
 * Every scan, comparison and materialized output is charged to its caller.
 * Reference: Microsoft Support FILTER/SORT/SORTBY/UNIQUE/SEQUENCE/TRANSPOSE. */
import { createArray, type CalculationArray, type ArrayScalar } from './array-values.js';

type ErrorValue=Extract<ArrayScalar,{kind:'error'}>;
type Unsupported={kind:'unsupported'};
const error=(value:ErrorValue['value']):ErrorValue=>({kind:'error',value});
const number=(value:number):ArrayScalar=>Number.isFinite(value)?{kind:'number',value:Object.is(value,-0)?0:value}:error('#NUM!');
export function sequenceArray(rows:number,columns:number,start:number,step:number,tick:()=>void,maximum:number):CalculationArray|ErrorValue {
  const height=Math.trunc(rows),width=Math.trunc(columns);
  if(height<0||width<0)return error('#VALUE!');
  if(!height||!width)return error('#CALC!');
  return createArray(height,width,(r,c)=>number(start+(r*width+c)*step),tick,maximum);
}
export function transposeArray(array:CalculationArray,tick:()=>void,maximum:number):CalculationArray {
  return createArray(array.columns,array.rows,(r,c)=>array.values[c*array.columns+r]!,tick,maximum);
}
export function filterArray(array:CalculationArray,include:CalculationArray,toBoolean:(value:ArrayScalar)=>boolean|ErrorValue,tick:()=>void,maximum:number):CalculationArray|ErrorValue|{kind:'empty'} {
  const byRows=include.columns===1&&include.rows===array.rows;
  const byColumns=include.rows===1&&include.columns===array.columns;
  if(!byRows&&!byColumns)return error('#VALUE!');
  const selected:number[]=[];
  for(let i=0;i<include.values.length;i++){
    tick();const flag=toBoolean(include.values[i]!);
    if(typeof flag!=='boolean')return flag;
    if(flag)selected.push(i);
  }
  if(!selected.length)return {kind:'empty'};
  return byRows?createArray(selected.length,array.columns,(r,c)=>array.values[selected[r]!*array.columns+c]!,tick,maximum):
    createArray(array.rows,selected.length,(r,c)=>array.values[r*array.columns+selected[c]!]!,tick,maximum);
}
function typeRank(value:ArrayScalar):number {
  return value.kind==='number'?0:value.kind==='string'?1:value.kind==='boolean'?2:value.kind==='error'?3:4;
}
/** A deterministic canonical sort. Locale collation (accent/kana-specific
 * order) requires a separately selected document sorting profile. */
function compare(a:ArrayScalar,b:ArrayScalar):number|undefined {
  if(a.kind!==b.kind)return typeRank(a)-typeRank(b);
  if(a.kind==='blank'||b.kind==='blank')return 0;
  const aa=a.kind==='string'?a.value.toUpperCase():a.value;
  const bb=b.kind==='string'?b.value.toUpperCase():b.value;
  if(aa===bb)return 0;
  if(a.kind==='string'&&b.kind==='string'&&(!/^[ A-Z0-9]*$/.test(String(aa))||!/^[ A-Z0-9]*$/.test(String(bb))))return undefined;
  if(a.kind==='error'&&b.kind==='error'){
    const order=['#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A'];
    const first=order.indexOf(a.value),second=order.indexOf(b.value);return first<0||second<0?undefined:first-second;
  }
  return aa===bb?0:aa<bb?-1:1;
}
export function sortArray(array:CalculationArray,index:number,order:number,byColumns:boolean,tick:()=>void,maximum:number):CalculationArray|ErrorValue|Unsupported {
  if(!Number.isInteger(index)||index<1||index>(byColumns?array.rows:array.columns)||order!==1&&order!==-1)return error('#VALUE!');
  const keys=byColumns?createArray(1,array.columns,(_r,c)=>array.values[(index-1)*array.columns+c]!,tick,maximum):
    createArray(array.rows,1,(r)=>array.values[r*array.columns+index-1]!,tick,maximum);
  return sortByArray(array,[{array:keys,order}],tick,maximum);
}
export function sortByArray(array:CalculationArray,keys:readonly {array:CalculationArray;order:number}[],tick:()=>void,maximum:number):CalculationArray|ErrorValue|Unsupported {
  const first=keys[0];if(!first)return error('#VALUE!');
  const byRows=first.array.columns===1&&first.array.rows===array.rows;
  const byColumns=!byRows&&first.array.rows===1&&first.array.columns===array.columns;
  if(!byRows&&!byColumns||keys.some(key=>(key.order!==1&&key.order!==-1)||(byRows?(key.array.columns!==1||key.array.rows!==array.rows):(key.array.rows!==1||key.array.columns!==array.columns))))return error('#VALUE!');
  const positions=Array.from({length:byRows?array.rows:array.columns},(_,i)=>{tick();return i;});
  let unverifiedOrder=false;
  positions.sort((a,b)=>{
    for(const key of keys){
      tick();const left=key.array.values[a]!,right=key.array.values[b]!;
      // Empty source cells sort last in either direction; they are only
      // converted to a displayed zero when the result is put in a cell.
      if(left.kind==='blank'&&right.kind!=='blank')return 1;
      if(right.kind==='blank'&&left.kind!=='blank')return -1;
      const result=compare(left,right);if(result===undefined){unverifiedOrder=true;return 0;}if(result)return result*key.order;
    }
    return a-b;
  });
  if(unverifiedOrder)return {kind:'unsupported'};
  return createArray(array.rows,array.columns,(r,c)=>array.values[(byRows?positions[r]!:r)*array.columns+(byColumns?positions[c]!:c)]!,tick,maximum);
}
interface UniqueBranch {children:Map<string,UniqueBranch>;count:number;index:number}
export function uniqueArray(array:CalculationArray,byColumns:boolean,exactlyOnce:boolean,tick:()=>void,maximum:number):CalculationArray|ErrorValue {
  const make=():UniqueBranch=>({children:new Map(),count:0,index:-1});
  const root=make(),ordered:UniqueBranch[]=[];
  const length=byColumns?array.columns:array.rows,width=byColumns?array.rows:array.columns;
  for(let i=0;i<length;i++){
    let branch=root;
    for(let j=0;j<width;j++){
      tick();const value=array.values[(byColumns?j:i)*array.columns+(byColumns?i:j)]!;
      if(value.kind==='string')for(let at=0;at<value.value.length;at+=256)tick();
      const key=value.kind==='blank'?'blank':`${value.kind}:${value.kind==='string'?value.value.toUpperCase():String(value.value)}`;
      let child=branch.children.get(key);
      if(!child){child=make();branch.children.set(key,child);}
      branch=child;
    }
    if(branch.count++===0){branch.index=i;ordered.push(branch);}
  }
  const selected=ordered.filter(branch=>{tick();return !exactlyOnce||branch.count===1;}).map(branch=>branch.index);
  if(!selected.length)return error('#CALC!');
  return byColumns?createArray(array.rows,selected.length,(r,c)=>array.values[r*array.columns+selected[c]!]!,tick,maximum):
    createArray(selected.length,array.columns,(r,c)=>array.values[selected[r]!*array.columns+c]!,tick,maximum);
}
