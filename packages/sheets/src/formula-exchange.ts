// SPDX-License-Identifier: MIT
import {FUTURE_FUNCTIONS,canonicalFunctionName} from './formula.js';

const futureNames=new Set<string>(FUTURE_FUNCTIONS);
/** Change only known function-call tokens. Literal text, quoted sheet names,
 * escaped quotes, named references, whitespace and unknown future functions
 * retain their exact source spelling. No global text replacement. */
function mapFutureCalls(source:string,native:boolean):string{
 let out='',index=0;
 while(index<source.length){
  const ch=source[index]!;
  if(ch==='"'||ch==="'"){
   const start=index++,quote=ch;
   while(index<source.length){
    if(source[index++]!==quote)continue;
    if(source[index]===quote){index++;continue;}
    break;
   }
   out+=source.slice(start,index);continue;
  }
  if(/[\p{L}_\\]/u.test(ch)){
   const start=index++;
   while(index<source.length&&/[\p{L}\p{N}_.$\\]/u.test(source[index]!))index++;
   const token=source.slice(start,index),canonical=canonicalFunctionName(token);
   let next=index;while(next<source.length&&/\s/u.test(source[next]!))next++;
   out+=source[next]==='('&&futureNames.has(canonical)?(native?'_xlfn.':'')+canonical:token;
  }else{out+=ch;index++;}
 }
 return out;
}
/** MS-XLSX 2.2.3 future function names are prefixed in the saved file. */
export function formulaToXlsx(source:string):string{return mapFutureCalls(source,true);}
/** The editable expression uses canonical IDs; the original package is still
 * retained by the source-preserving adapter, including all unknown content. */
export function formulaFromXlsx(source:string):string{return mapFutureCalls(source,false);}
