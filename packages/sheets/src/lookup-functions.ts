// SPDX-License-Identifier: MIT
/** SHT-03: original XLOOKUP/XMATCH index selection. Return-array projection and
 * scalar/array lifting belong to the calculation engine, not this module.
 *
 * Microsoft documents match/search modes and the sorted-input precondition:
 * https://support.microsoft.com/en-us/excel/functions/xlookup-function
 * https://support.microsoft.com/en-us/excel/functions/xmatch-function
 * Empty and error-key behavior is also checked against author-published Excel
 * observations; see tests/m32-lookup-functions.test.ts for provenance/limits.
 */
import type { CellValue } from '@office-ex/core';

export type LookupScalar = Exclude<CellValue, {kind:'formula'}>;
export type LookupUnsupported = {kind:'unsupported'};
export type LookupError = Extract<LookupScalar, {kind:'error'}>;
export interface LookupEntry {readonly index:number; readonly value:LookupScalar|LookupUnsupported}
export interface LookupVector {
  readonly length:number;
  get(index:number):LookupScalar|LookupUnsupported;
  /** Stored coordinates only, in strict ascending/descending order. All other
   * coordinates are physical blanks. Values are fetched only when reached. */
  indices?(direction:1|-1):Iterable<number>;
  /** Alternative sparse adapter. For fully lazy evaluation, value must be a
   * getter: a gap can match before the following stored value is inspected. */
  entries?(direction:1|-1):Iterable<LookupEntry>;
}
export type LookupMatchResult = {kind:'match';index:number}|{kind:'not-found'}|LookupError|LookupUnsupported;
type Tick = ()=>void;
type Key = Exclude<LookupScalar,{kind:'string'}>|{kind:'string';value:string};
type Ordering = -1|0|1|LookupUnsupported;
const blank:LookupScalar = {kind:'blank'};
const unsupported = ():LookupUnsupported=>({kind:'unsupported'});
const valueError = ():LookupError=>({kind:'error',value:'#VALUE!'});
const sign = (value:number):-1|0|1=>value<0?-1:value>0?1:0;
const kindOrder = {number:0,string:1,boolean:2,error:3,blank:4} as const;
const errorOrder:Partial<Record<LookupError['value'],number>> = {
  '#NULL!':1,'#DIV/0!':2,'#VALUE!':3,'#REF!':4,'#NAME?':5,'#NUM!':6,'#N/A':7,
};

/** Normalization is used for comparison only; source text is never rewritten.
 * These folds have published Windows Excel observations. Width and kana stay
 * distinct. This is not a general Windows NLS/Excel locale implementation. */
function textKey(value:string,tick:Tick):string {
  for(let i=0;i<value.length;i++)tick();
  return value.normalize('NFC').toUpperCase().replace(/\u00c6/g,'AE').replace(/\u00ad/g,'').normalize('NFC');
}

function key(value:LookupScalar,tick:Tick):Key|LookupUnsupported {
  if(value.kind==='number'&&!Number.isFinite(value.value))return unsupported();
  return value.kind==='string'?{kind:'string',value:textKey(value.value,tick)}:value;
}

function equal(left:Key,right:Key):boolean {
  return left.kind===right.kind&&(left.kind==='blank'||right.kind!=='blank'&&left.value===right.value);
}

function compare(left:Key,right:Key,tick:Tick):Ordering {
  tick();
  if(left.kind!==right.kind)return sign(kindOrder[left.kind]-kindOrder[right.kind]);
  if(equal(left,right))return 0;
  if(left.kind==='number'&&right.kind==='number')return left.value<right.value?-1:1;
  if(left.kind==='boolean'&&right.kind==='boolean')return left.value?1:-1;
  if(left.kind==='error'&&right.kind==='error'){
    const a=errorOrder[left.value],b=errorOrder[right.value];
    // SPILL/CALC and future error ordering is not inferred from their spelling.
    return a===undefined||b===undefined?unsupported():sign(a-b);
  }
  if(left.kind==='string'&&right.kind==='string'){
    // Do not let the runtime locale, ICU version or Unicode code-point order
    // manufacture an Excel result for an unverified collation. Exact matching
    // remains available for Unicode, including the observed folds above.
    if(!/^[ A-Z0-9\u0391-\u03a9]*$/.test(left.value)||!/^[ A-Z0-9\u0391-\u03a9]*$/.test(right.value))return unsupported();
    return left.value<right.value?-1:1;
  }
  return 0;
}

type PatternToken = {kind:'star'}|{kind:'one'}|{kind:'literal';unit:string};
function patternTokens(pattern:string,tick:Tick):PatternToken[] {
  const tokens:PatternToken[]=[];
  // Index UTF-16 code units deliberately: Excel XMATCH's ? consumes one unit,
  // so an astral character needs ?? in the published Windows capture.
  for(let i=0;i<pattern.length;i++){
    tick();
    const unit=pattern[i]!;
    if(unit==='~'&&i+1<pattern.length&&['*','?','~'].includes(pattern[i+1]!))tokens.push({kind:'literal',unit:pattern[++i]!});
    else if(unit==='*'){if(tokens.at(-1)?.kind!=='star')tokens.push({kind:'star'});}
    else if(unit==='?')tokens.push({kind:'one'});
    else tokens.push({kind:'literal',unit});
  }
  return tokens;
}

function wildcardMatch(tokens:readonly PatternToken[],value:string,tick:Tick):boolean {
  let at=0,position=0,star=-1,retry=0;
  while(position<value.length){
    tick();
    const token=tokens[at];
    if(token?.kind==='one'||token?.kind==='literal'&&token.unit.toUpperCase()===value[position]!.toUpperCase()){
      at++;position++;
    }else if(token?.kind==='star'){
      star=at++;retry=position;
    }else if(star>=0){
      at=star+1;position=++retry;
    }else return false;
  }
  while(tokens[at]?.kind==='star'){tick();at++;}
  return at===tokens.length;
}

/** A blank run needs only its first position in the requested direction. All
 * of its keys compare equally, and linear modes retain the first equal key. */
function* candidates(vector:LookupVector,direction:1|-1,tick:Tick):Generator<LookupEntry> {
  if(!vector.indices&&!vector.entries){
    for(let index=direction===1?0:vector.length-1;index>=0&&index<vector.length;index+=direction){
      tick();yield {index,get value(){return vector.get(index);}};
    }
    return;
  }
  const stored:Iterable<LookupEntry> = vector.indices
    ? (function*(){for(const index of vector.indices!(direction))yield {index,get value(){return vector.get(index);}};})()
    : vector.entries!(direction);
  let next=direction===1?0:vector.length-1;
  for(const entry of stored){
    tick();
    const index=entry.index;
    if(!Number.isSafeInteger(index)||index<0||index>=vector.length||(index-next)*direction<0){
      yield {index:-1,value:unsupported()};return;
    }
    if(index!==next)yield {index:next,value:blank};
    yield entry;
    next=index+direction;
  }
  if(next>=0&&next<vector.length){tick();yield {index:next,value:blank};}
}

/** Select a zero-based index without expanding a range or reading the return
 * array. not-found is separate from error so XLOOKUP's fallback stays lazy and
 * cannot replace an error in lookup_value with if_not_found.
 *
 * Binary modes intentionally probe the supplied order; Microsoft requires it
 * to be sorted and specifies invalid results for unsorted input. They do not
 * secretly sort, scan the full range, or promise a first/last duplicate. */
export function lookupMatch(
  value:LookupScalar|{kind:'missing'},vector:LookupVector,matchMode=0,searchMode=1,tick:Tick=()=>{},
):LookupMatchResult {
  if(value.kind==='error')return value;
  // Newer Microsoft 365 also accepts regex mode 3. Preserve it as unsupported
  // until Excel's regex dialect and its limits are implemented independently.
  if(matchMode===3)return unsupported();
  if(!Number.isSafeInteger(vector.length)||vector.length<0||![-1,0,1,2].includes(matchMode)||![-2,-1,1,2].includes(searchMode))return valueError();
  if(matchMode===2&&Math.abs(searchMode)===2)return valueError();
  const target=value.kind==='missing'?blank:value;
  const targetKey=key(target,tick);
  if(targetKey.kind==='unsupported')return targetKey;
  if(vector.length===0)return {kind:'not-found'};

  if(Math.abs(searchMode)===2){
    let low=0,high=vector.length-1,best=-1;
    const direction=searchMode===2?1:-1;
    while(low<=high){
      tick();
      const middle=low+Math.floor((high-low)/2),raw=vector.get(middle);
      if(raw.kind==='unsupported')return raw;
      const current=key(raw,tick);
      if(current.kind==='unsupported')return current;
      const order=compare(current,targetKey,tick);
      if(typeof order!=='number')return order;
      if(order===0)return {kind:'match',index:middle};
      if(matchMode===-1&&order<0||matchMode===1&&order>0)best=middle;
      if(order*direction<0)low=middle+1;
      else high=middle-1;
    }
    return best<0?{kind:'not-found'}:{kind:'match',index:best};
  }

  const pattern=matchMode===2&&target.kind==='string'?patternTokens(target.value,tick):undefined;
  let best:{index:number;key:Key}|undefined;
  let unverifiedOrder=false;
  for(const entry of candidates(vector,searchMode===1?1:-1,tick)){
    const raw=entry.value;
    if(raw.kind==='unsupported')return raw;
    if(pattern){
      if(raw.kind==='string'&&wildcardMatch(pattern,raw.value,tick))return {kind:'match',index:entry.index};
      continue;
    }
    const current=key(raw,tick);
    if(current.kind==='unsupported')return current;
    tick();
    if(equal(current,targetKey))return {kind:'match',index:entry.index};
    if(matchMode===0||matchMode===2)continue;
    const order=compare(current,targetKey,tick);
    // A later exact hit does not depend on which approximate key was closer.
    // Continue the ordered scan, while preserving uncertainty if no exact hit
    // exists. An unsupported dependency above still stops immediately.
    if(typeof order!=='number'){unverifiedOrder=true;continue;}
    if(matchMode===-1&&order>=0||matchMode===1&&order<=0)continue;
    if(!best){best={index:entry.index,key:current};continue;}
    const improvement=compare(current,best.key,tick);
    if(typeof improvement!=='number'){unverifiedOrder=true;continue;}
    if(matchMode===-1&&improvement>0||matchMode===1&&improvement<0)best={index:entry.index,key:current};
  }
  return unverifiedOrder?unsupported():best?{kind:'match',index:best.index}:{kind:'not-found'};
}
