// SPDX-License-Identifier: MIT
/** Bounded code-point substring/wildcard search. Split '*' into ordered
 * fixed-length segments; the earliest ending segment leaves the maximum
 * possible suffix for the remaining segments. No regex execution or
 * quadratic suffix copies. Every comparison/scan charges tick(). */
type Tick=()=>void;
type Token=string|null; // null is the '?' wildcard
const fold=(c:string,insensitive:boolean)=>insensitive?c.toUpperCase():c;
function literalSearch(hay:readonly string[],needle:readonly string[],start:number,tick:Tick):number{
 const table=new Int32Array(needle.length);
 for(let i=1,j=0;i<needle.length;){
  tick();if(needle[i]===needle[j])table[i++]=++j;else if(j)j=table[j-1]!;else i++;
 }
 for(let i=start,j=0;i<hay.length;){
  tick();if(hay[i]===needle[j]){i++;if(++j===needle.length)return i-j;}
  else if(j)j=table[j-1]!;else i++;
 }
 return -1;
}
function segmentSearch(hay:readonly string[],segment:readonly Token[],start:number,tick:Tick):number{
 if(segment.length>hay.length-start)return -1;
 if(segment.every(c=>c!==null))return literalSearch(hay,segment as readonly string[],start,tick);
 // Shift-And for mixed literal/? segments. Bound BigInt mask length and
 // map storage; a longer segment uses explicit charged comparisons.
 if(segment.length<=1024){
  let any=0n,state=0n;const masks=new Map<string,bigint>();
  for(let i=0;i<segment.length;i++){
   tick();const bit=1n<<BigInt(i),c=segment[i]!;
   if(c===null)any|=bit;else masks.set(c,(masks.get(c)??0n)|bit);
  }
  const last=1n<<BigInt(segment.length-1);
  for(let i=start;i<hay.length;i++){
   tick();state=((state<<1n)|1n)&(any|(masks.get(hay[i]!)??0n));
   if(state&last)return i-segment.length+1;
  }
  return -1;
 }
 for(let i=start;i<=hay.length-segment.length;i++){
  let j=0;for(;j<segment.length;j++){tick();const c=segment[j];if(c!==null&&c!==hay[i+j])break;}
  if(j===segment.length)return i;
 }
 return -1;
}
/** Return a zero-based code-point position. Caller validates the start
 * boundary. Case folding is per source code point, never a transformed
 * string whose expanded length could corrupt the returned coordinate. */
export function findTextPosition(pattern:string,source:string,start:number,insensitive:boolean,wildcards:boolean,tick:Tick):number{
 const raw=Array.from(pattern),hay=Array.from(source,c=>{tick();return fold(c,insensitive);});
 let segment:Token[]=[],segments:Token[][]=[],leadingStar=false;
 for(let i=0;i<raw.length;i++){
  tick();const c=raw[i]!;
  if(wildcards&&c==='~'&&i+1<raw.length&&['~','*','?'].includes(raw[i+1]!))segment.push(fold(raw[++i]!,insensitive));
  else if(wildcards&&c==='*'){
   if(i===0)leadingStar=true;
   if(segment.length){segments.push(segment);segment=[];}
  }else segment.push(wildcards&&c==='?'?null:fold(c,insensitive));
 }
 if(segment.length)segments.push(segment);
 if(!segments.length)return start;
 let cursor=start,first=-1;
 for(const tokens of segments){
  const position=segmentSearch(hay,tokens,cursor,tick);
  if(position<0)return -1;
  if(first<0)first=position;
  cursor=position+tokens.length;
 }
 return leadingStar?start:first;
}
