// SPDX-License-Identifier: MIT
/** Bounded offline cube over an explicitly declared worksheet fact range.
 * No provider discovery, external access, MDX execution or implicit connections.
 * Standard MDX member/tuple/set expressions in this admitted profile are parsed
 * as data, not executable text. Other providers remain unsupported. */
import type {CalculatedValue} from './calculation.js';
export type CubeScalar=CalculatedValue;
type Text=Extract<CubeScalar,{kind:'string'}>;
type Member={readonly field:string;readonly key:string};
export type CubeTuple=readonly Member[];
export interface CubeToken {readonly connection:string;readonly kind:'member'|'set';readonly tuples:readonly CubeTuple[]}
export type CubeArgument={readonly value:CubeScalar;readonly token?:CubeToken;readonly items?:readonly CubeArgument[]};
type Failure={readonly kind:'unsupported'}|Extract<CubeScalar,{kind:'error'}>;
type Outcome={readonly value:CubeScalar;readonly token?:CubeToken}|{readonly unsupported:true};
export type CubeRangeReader=(name:string)=>readonly (readonly CubeScalar[])[]|undefined|'unsupported';
const str=(value:string):Text=>({kind:'string',value});
const number=(value:number):CubeScalar=>Number.isFinite(value)?{kind:'number',value}:{kind:'error',value:'#NUM!'};
const err=(value:Extract<CubeScalar,{kind:'error'}>['value']):Failure=>({kind:'error',value});
const fail=(value:Extract<CubeScalar,{kind:'error'}>['value']):Outcome=>({value:{kind:'error',value}});
const unsupported:Outcome={unsupported:true};
const noProvider={kind:'unsupported'} as const;
const lower=(v:string)=>v.toLowerCase();
const equal=(a:string,b:string)=>lower(a)===lower(b);
const id=/^EXCUBE_[A-Za-z][A-Za-z0-9_]{0,63}$/i;
const fieldPattern=/^[^\[\]\x00-\x1f\x7f]{1,128}$/u;
const scalarKey=(v:CubeScalar):string|undefined=>v.kind==='string'&&v.value.length>0&&v.value.length<=255&&!/[\x00-\x1f\x7f]/.test(v.value)?v.value:v.kind==='number'?String(v.value):undefined;
const memberKey=(m:Member)=>JSON.stringify([lower(m.field),lower(m.key)]);
const quote=(s:string)=>'['+s.replaceAll(']',']]')+']';
const unique=(m:Member)=>quote(m.field)+(m.field==='Measures'?'.':'.&')+quote(m.key);
const tupleKey=(t:CubeTuple)=>JSON.stringify(t.map(memberKey).sort());
const cap=(t:CubeTuple)=>t.map(m=>m.key).join(', ');
const MAX_SET=512,MAX_ROWS=10001,MAX_COLS=32;
interface Field {readonly name:string;readonly index:number;readonly measure:boolean;readonly members:ReadonlyMap<string,string>}
interface Cube {readonly name:string;readonly fields:ReadonlyMap<string,Field>;readonly measures:ReadonlyMap<string,Field>;readonly defaultMeasure:Field;readonly facts:readonly (readonly (string|number|null)[])[]}
function buildCube(name:string,rows:readonly (readonly CubeScalar[])[],tick:()=>void):Cube|Failure{
 if(rows.length<2||rows.length>MAX_ROWS||!rows[0]||rows[0].length<1||rows[0].length>MAX_COLS)return err('#VALUE!');
 const fields=new Map<string,Field>(),measures=new Map<string,Field>(),dimensions:Field[]=[],columns:Field[]=[];
 for(const [index,value]of rows[0].entries()){
  tick();if(value.kind!=='string')return err('#VALUE!');
  const m=/^(D|M):(.+)$/i.exec(value.value);if(!m||!fieldPattern.test(m[2]!)||equal(m[2]!,'Measures')||m[2]!==m[2]!.trim())return err('#VALUE!');
  const name=m[2]!,measure=m[1]!.toUpperCase()==='M',key=lower(name);
  if(fields.has(key)||measures.has(key))return err('#VALUE!');
  const field:Field={name,index,measure,members:new Map()};
  columns.push(field);(measure?measures:fields).set(key,field);if(!measure)dimensions.push(field);
 }
 const defaultMeasure=measures.values().next().value;if(!defaultMeasure)return err('#VALUE!');
 const facts:(string|number|null)[][]=[];
 for(const row of rows.slice(1)){
  if(row.length!==columns.length)return err('#VALUE!');
  if(row.every(v=>v.kind==='blank'))continue;
  const fact:(string|number|null)[]=[];
  for(const f of columns){
   tick();const value=row[f.index]!;
   if(f.measure){if(value.kind!=='number'&&value.kind!=='blank')return err('#VALUE!');fact.push(value.kind==='blank'?null:value.value);continue;}
   const key=scalarKey(value);if(key===undefined)return err('#VALUE!');
   const members=f.members as Map<string,string>,old=members.get(lower(key));
   if(old!==undefined&&old!==key)return err('#VALUE!');
   members.set(lower(key),key);fact.push(key);
  }
  facts.push(fact);
 }
 return {name,fields,measures,defaultMeasure,facts};
}
function split(s:string):string[]|undefined{
 // Split only top-level commas, respecting escaped bracket names and tuples.
 const out:string[]=[];let start=0,bracket=false,depth=0;
 for(let i=0;i<s.length;i++){
  const c=s[i];if(bracket){if(c===']'){if(s[i+1]===']'){i++;continue;}bracket=false;}continue;}
  if(c==='['){bracket=true;continue;}if(c==='(')depth++;else if(c===')'){if(--depth<0)return;}
  else if(c===','&&depth===0){out.push(s.slice(start,i).trim());start=i+1;}
 }
 if(bracket||depth!==0)return;out.push(s.slice(start).trim());return out;
}
function pieces(s:string):{parts:string[];keyed:boolean}|undefined{
 let p=0;const parts:string[]=[];let keyed=false;
 while(p<s.length){
  if(parts.length){if(s[p++]!=='.')return;if(s[p]==='&'){p++;keyed=true;}else if(keyed)return;}
  if(s[p++]!=='[')return;let name='',closed=false;
  while(p<s.length){const c=s[p++]!;if(c!==']'){name+=c;continue;}if(s[p]===']'){p++;name+=']';continue;}closed=true;break;}
  if(!closed||!name||name.length>255)return;parts.push(name);
  if(parts.length>3)return;
 }
 return {parts,keyed};
}
function parseMember(c:Cube,s:string):Member|undefined{
 const p=pieces(s.trim());if(!p||p.parts.length<2)return;
 const [a,b,d]=p.parts;
 if(equal(a!,'Measures')){
  if(p.parts.length!==2||p.keyed)return;const f=c.measures.get(lower(b!));return f?{field:'Measures',key:f.name}:undefined;
 }
 const f=c.fields.get(lower(a!));if(!f||p.parts.length===3&&!equal(b!,f.name))return;
 const key=f.members.get(lower(d??b!));return key===undefined?undefined:{field:f.name,key};
}
function parseTuple(c:Cube,s:string):CubeTuple|undefined{
 const text=s.trim(),items=text.startsWith('(')&&text.endsWith(')')?split(text.slice(1,-1)):[text];
 if(!items||!items.length||items.length>MAX_COLS)return;
 const members:Member[]=[],seen=new Set<string>();
 for(const item of items){const m=parseMember(c,item);if(!m||seen.has(lower(m.field)))return;seen.add(lower(m.field));members.push(m);}
 return members;
}
function setFromText(c:Cube,s:string):CubeTuple[]|undefined{
 if(s.length>32767)return;
 const text=s.trim();
 const members=/^(.+)\.Members$/i.exec(text)||/^(.+)\.\[All\]\.Children$/i.exec(text);
 if(members){
  const p=pieces(members[1]!);if(!p||p.keyed||p.parts.length>2||p.parts.length===2&&!equal(p.parts[0]!,p.parts[1]!))return;
  const f=c.fields.get(lower(p.parts[0]!));if(!f||f.members.size>MAX_SET)return;
  return [...f.members.values()].map(key=>[{field:f.name,key}]);
 }
 if(text==='{}')return [];
 const items=text.startsWith('{')&&text.endsWith('}')?split(text.slice(1,-1)):[text];
 if(!items||items.length>MAX_SET)return;
 const out:CubeTuple[]=[];for(const item of items){const tuple=parseTuple(c,item);if(!tuple)return;out.push(tuple);}return out;
}
function sameSignature(a:CubeTuple,b:CubeTuple):boolean{return a.length===b.length&&a.map(m=>lower(m.field)).sort().join('\0')===b.map(m=>lower(m.field)).sort().join('\0');}
function set(c:Cube,arg:CubeArgument):CubeTuple[]|undefined{
 if(arg.token){if(!equal(c.name,arg.token.connection))return;return [...arg.token.tuples];}
 if(arg.items){const out:CubeTuple[]=[];for(const a of arg.items){const x=set(c,a);if(!x||out.length+x.length>MAX_SET)return;out.push(...x);}return out;}
 return arg.value.kind==='string'?setFromText(c,arg.value.value):undefined;
}
function tuple(c:Cube,arg:CubeArgument):CubeTuple|undefined{
 if(arg.token){return arg.token.kind==='member'&&equal(c.name,arg.token.connection)?arg.token.tuples[0]:undefined;}
 if(arg.items){const out:Member[]=[],seen=new Set<string>();for(const a of arg.items){const t=tuple(c,a);if(!t)return;for(const m of t){if(seen.has(lower(m.field)))return;seen.add(lower(m.field));out.push(m);}}return out.length?out:undefined;}
 return arg.value.kind==='string'?parseTuple(c,arg.value.value):undefined;
}
function distinct(ts:readonly CubeTuple[]):CubeTuple[]{const seen=new Set<string>();return ts.filter(t=>{const k=tupleKey(t);if(seen.has(k))return false;seen.add(k);return true;});}
function value(c:Cube,groups:readonly (readonly CubeTuple[])[],tick:()=>void):CubeScalar{
 let measure:Field|undefined;const used=new Set<string>();
 for(const group of groups){
  if(!group.length)return str('');
  if(group.length>MAX_SET||group.some(t=>!sameSignature(t,group[0]!)))return {kind:'error',value:'#N/A'};
  for(const m of group[0]!){
   const field=lower(m.field);if(used.has(field))return {kind:'error',value:'#N/A'};used.add(field);
   if(field==='measures'){
    if(group.some(t=>!equal(t.find(x=>equal(x.field,'Measures'))?.key??'',m.key)))return {kind:'error',value:'#N/A'};
    measure=c.measures.get(lower(m.key));if(!measure)return {kind:'error',value:'#N/A'};
   }
  }
 }
 measure??=c.defaultMeasure;
 let sum=0,count=0;
 for(const fact of c.facts){
  tick();let matches=true;
  for(const group of groups){
   let matched=false;
   for(const t of group){tick();if(t.every(m=>m.field==='Measures'||equal(String(fact[c.fields.get(lower(m.field))!.index]),m.key))){matched=true;break;}}
   if(!matched){matches=false;break;}
  }
  if(!matches)continue;const x=fact[measure.index];if(typeof x==='number'){sum+=x;count++;}
 }
 return count?number(sum):str('');
}
const caption=(arg:CubeArgument|undefined,fallback:string):string|undefined=>!arg||arg.value.kind==='blank'?fallback:arg.value.kind==='string'?arg.value.value:undefined;
const tokenResult=(c:Cube,kind:CubeToken['kind'],tuples:readonly CubeTuple[],label:string):Outcome=>({value:str(label),token:{connection:c.name,kind,tuples}});
const isFailure=(v:Cube|Failure):v is Failure=>'kind'in v;
export class LocalCubeContext{
 readonly #read:CubeRangeReader;readonly #tick:()=>void;readonly #cache=new Map<string,Cube|Failure>();
 constructor(read:CubeRangeReader,tick:()=>void){this.#read=read;this.#tick=tick;}
 #cube(name:string):Cube|Failure{
  const key=lower(name);if(this.#cache.has(key))return this.#cache.get(key)!;
  if(!id.test(name))return noProvider;
  const rows=this.#read(name),c=rows==='unsupported'?noProvider:rows===undefined?err('#NAME?'):buildCube(name,rows,this.#tick);
  this.#cache.set(key,c);return c;
 }
 call(name:string,args:readonly CubeArgument[]):Outcome{
  const tick=this.#tick,n=args.length,missing=(i:number)=>!args[i]||args[i]!.value.kind==='blank'&&!args[i]!.items&&!args[i]!.token;
  for(const a of args)if(a.value.kind==='error')return {value:a.value};
  if(name==='CUBESETCOUNT'){
   if(n!==1)return fail('#VALUE!');const token=args[0]?.token;
   return token?.kind==='set'?{value:number(token.tuples.length)}:fail('#N/A');
  }
  if(!args[0]||args[0].value.kind!=='string')return fail('#VALUE!');
  const cube=this.#cube(args[0].value.value);if(isFailure(cube))return cube.kind==='unsupported'?unsupported:{value:cube};
  const c=cube;
  if(name==='CUBEMEMBER'){
   if(n<2||n>3||missing(1))return fail('#VALUE!');const t=tuple(c,args[1]!);if(!t)return fail('#N/A');
   const label=caption(args[2],cap(t));return label===undefined?fail('#VALUE!'):tokenResult(c,'member',[t],label);
  }
  if(name==='CUBEMEMBERPROPERTY'){
   if(n!==3||missing(1)||args[2]!.value.kind!=='string')return fail('#VALUE!');
   const t=tuple(c,args[1]!);if(!t||t.length!==1)return fail('#N/A');const m=t[0]!,prop=args[2]!.value.value.toUpperCase();
   if(['MEMBER_NAME','MEMBER_CAPTION','MEMBER_KEY','KEY'].includes(prop))return {value:str(m.key)};
   if(prop==='MEMBER_UNIQUE_NAME')return {value:str(unique(m))};
   if(prop==='LEVEL_NUMBER')return {value:number(1)};
   const rows=this.#read(c.name+'_PROPERTIES');
   if(rows==='unsupported')return unsupported;
   if(rows&&rows.length){
    if(rows[0]!.length!==3||rows[0]!.map(v=>v.kind==='string'?v.value.toLowerCase():'').join(',')!=='member,property,value')return fail('#VALUE!');
    let found:CubeScalar|undefined;
    for(const row of rows.slice(1)){
     tick();if(row.every(v=>v.kind==='blank'))continue;
     if(row.length!==3||row[0]!.kind!=='string'||row[1]!.kind!=='string')return fail('#VALUE!');
     const candidate=parseTuple(c,row[0]!.value);if(!candidate||candidate.length!==1)return fail('#VALUE!');
     if(tupleKey(candidate)===tupleKey(t)&&equal(row[1]!.value,prop)){if(found)return fail('#VALUE!');found=row[2]!;}
    }
    if(found)return {value:found};
   }
   return fail('#N/A');
  }
  if(name==='CUBEKPIMEMBER'){
   if(n<3||n>4||args[1]!.value.kind!=='string'||args[2]!.value.kind!=='number')return fail('#VALUE!');
   const kpi=args[1]!.value.value,property=args[2]!.value.value,labels=['Value','Goal','Status','Trend','Weight','CurrentTimeMember'];
   if(!Number.isInteger(property)||property<1||property>6)return fail('#N/A');
   const rows=this.#read(c.name+'_KPI');if(rows==='unsupported')return unsupported;if(!rows?.length)return fail('#N/A');
   if(rows[0]!.length!==3||rows[0]!.map(v=>v.kind==='string'?v.value.toLowerCase():'').join(',')!=='name,property,member')return fail('#VALUE!');
   let t:CubeTuple|undefined;
   for(const row of rows.slice(1)){
    tick();if(row.every(v=>v.kind==='blank'))continue;
    if(row.length!==3||row[0]!.kind!=='string'||row[1]!.kind!=='number'||row[2]!.kind!=='string')return fail('#VALUE!');
    if(equal(row[0]!.value,kpi)&&row[1]!.value===property){if(t)return fail('#VALUE!');t=parseTuple(c,row[2]!.value);if(!t)return fail('#N/A');}
   }
   if(!t)return fail('#N/A');
   if(property<6&&!t.some(m=>m.field==='Measures')||property===6&&t.some(m=>m.field==='Measures'))return fail('#N/A');
   const label=caption(args[3],property===1?kpi:kpi+' '+labels[property-1]);return label===undefined?fail('#VALUE!'):tokenResult(c,'member',[t],label);
  }
  if(name==='CUBESET'||name==='CUBERANKEDMEMBER'){
   if(n<2||missing(1)||name==='CUBESET'&&n>5||name==='CUBERANKEDMEMBER'&&(n<3||n>4))return fail('#VALUE!');
   const raw=set(c,args[1]!);if(!raw||raw.length>MAX_SET||raw.some(t=>!sameSignature(t,raw[0]!)))return fail('#N/A');
   let ts=distinct(raw);
   if(name==='CUBERANKEDMEMBER'){
    const rank=args[2]!.value;if(rank.kind!=='number'||!Number.isInteger(rank.value)||rank.value<1||rank.value>ts.length)return fail('#N/A');
    const t=ts[rank.value-1]!,label=caption(args[3],cap(t));return label===undefined?fail('#VALUE!'):tokenResult(c,'member',[t],label);
   }
   const sort=missing(3)?0:args[3]!.value.kind==='number'?args[3]!.value.value:-1;
   if(!Number.isInteger(sort)||sort<0||sort>6)return fail('#VALUE!');
   if(sort===1||sort===2){
    const measure=missing(4)?undefined:tuple(c,args[4]!);if(!measure||measure.length!==1||measure[0]!.field!=='Measures')return fail('#VALUE!');
    const scored=ts.map((t,i)=>({t,i,score:value(c,[[t],[measure]],tick)}));if(scored.some(x=>x.score.kind==='error'))return fail('#N/A');
    scored.sort((a,b)=>{tick();const av=a.score.kind==='number'?a.score.value:0,bv=b.score.kind==='number'?b.score.value:0;return (sort===1?av-bv:bv-av)||a.i-b.i;});ts=scored.map(x=>x.t);
   }else if(sort===3||sort===4){
    ts=ts.map((t,i)=>({t,i})).sort((a,b)=>{tick();const x=lower(a.t.at(-1)!.key),y=lower(b.t.at(-1)!.key);return (sort===3?1:-1)*(x<y?-1:x>y?1:0)||a.i-b.i;}).map(x=>x.t);
   }else if(sort===5||sort===6){
    // Flat dimensions have source-order natural rank.
    const order=(m:Member)=>m.field==='Measures'?[...c.measures.keys()].indexOf(lower(m.key)):[...c.fields.get(lower(m.field))!.members.keys()].indexOf(lower(m.key));
    ts=ts.map((t,i)=>({t,i,ranks:t.map(order)})).sort((a,b)=>{tick();for(let i=0;i<a.ranks.length;i++){const d=a.ranks[i]!-b.ranks[i]!;if(d)return sort===5?d:-d;}return a.i-b.i;}).map(x=>x.t);
   }
   const label=caption(args[2],args[1]!.value.kind==='string'?args[1]!.value.value:'Set');
   return label===undefined?fail('#VALUE!'):tokenResult(c,'set',ts,label);
  }
  if(name==='CUBEVALUE'){
   if(n>33)return fail('#VALUE!');const groups:CubeTuple[][]=[];
   for(const arg of args.slice(1)){
    if(arg.value.kind==='blank'&&!arg.token&&!arg.items)continue;
    const ts=set(c,arg);if(!ts||ts.length>MAX_SET)return fail('#N/A');groups.push(distinct(ts));
   }
   return {value:value(c,groups,tick)};
  }
  return unsupported;
 }
}

