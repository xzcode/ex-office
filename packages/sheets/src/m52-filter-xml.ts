// SPDX-License-Identifier: MIT
/** Bounded local XML/XPath subset. No resolver, DTD, network, filesystem,
 * namespace rewriting, dynamic code or external XPath engine. */
import type {CellValue} from '@office-ex/core';
import type {CalculationArray} from './array-values.js';
import {checkArraySize} from './array-values.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Invalid={kind:'error';value:'#VALUE!'};
type Unsupported={kind:'unsupported'};
type Tick=()=>void;
const invalid=():Invalid=>({kind:'error',value:'#VALUE!'});
const unknown=():Unsupported=>({kind:'unsupported'});
class XMLFailure extends Error{constructor(readonly unsupported=false){super('XML query');}}
const fail=(unsupported=false):never=>{throw new XMLFailure(unsupported);};
interface XNode {name:string;attrs:Map<string,string>;children:(XNode|string)[]}
const NAME=/^[A-Za-z_][A-Za-z0-9_.-]*/;
function validCode(n:number){return n===9||n===10||n===13||n>=32&&n<=0xd7ff||n>=0xe000&&n<=0xfffd||n>=0x10000&&n<=0x10ffff;}
function decode(value:string,tick:Tick):string{
 let result='',start=0;
 for(let i=0;i<value.length;){
  tick();const n=value.codePointAt(i)!;if(!validCode(n))fail();
  if(n!==38){i+=n>0xffff?2:1;continue;}
  result+=value.slice(start,i);const end=value.indexOf(';',i+1);
  if(end<0||end-i>16)fail();const entity=value.slice(i+1,end);
  const named:Readonly<Record<string,string>>={amp:'&',lt:'<',gt:'>',apos:"'",quot:'"'};
  if(Object.hasOwn(named,entity))result+=named[entity]!;
  else{
   if(!/^#(?:[0-9]+|x[0-9a-fA-F]+)$/.test(entity))fail();
   const point=entity.startsWith('#x')?parseInt(entity.slice(2),16):Number(entity.slice(1));
   if(!validCode(point))fail();result+=String.fromCodePoint(point);
  }
  i=end+1;start=i;
 }
 return result+value.slice(start);
}
function parse(source:string,tick:Tick):XNode{
 if(source.length>32767)fail(true);
 source=source.replace(/^\uFEFF/,'').replace(/\r\n?/g,'\n');
 for(const c of source){tick();if(!validCode(c.codePointAt(0)!))fail();}
 let at=0,root:XNode|undefined,nodes=0;
 const stack:XNode[]=[];
 const ws=()=>{while(/[ \t\n]/.test(source[at]??'')&&at<source.length){tick();at++;}};
 const name=()=>{const match=NAME.exec(source.slice(at));if(!match)fail();at+=match![0].length;if(source[at]===':')fail(true);return match![0];};
 const add=(text:string)=>{if(stack.length)stack.at(-1)!.children.push(text);else if(text.trim())fail();};
 if(source.startsWith('<?xml ')){
  const end=source.indexOf('?>');if(end<0||end>255)fail();
  if(!/^<\?xml\s+version\s*=\s*(["'])1\.0\1(?:\s+encoding\s*=\s*(["'])UTF-8\2)?(?:\s+standalone\s*=\s*(["'])(?:yes|no)\3)?\s*\?>$/i.test(source.slice(0,end+2)))fail(true);
  at=end+2;
 }
 while(at<source.length){
  tick();
  if(source[at]!=='<'){
   const end=source.indexOf('<',at),stop=end<0?source.length:end,part=source.slice(at,stop);
   if(part.includes(']]>'))fail();add(decode(part,tick));at=stop;continue;
  }
  if(source.startsWith('<!--',at)){
   const end=source.indexOf('-->',at+4);if(end<0||source.slice(at+4,end).includes('--')||source.slice(at+4,end).endsWith('-'))fail();at=end+3;continue;
  }
  if(source.startsWith('<![CDATA[',at)){
   if(!stack.length)fail();const end=source.indexOf(']]>',at+9);if(end<0)fail();const text=source.slice(at+9,end);
   for(const ch of text){tick();if(!validCode(ch.codePointAt(0)!))fail();}add(text);at=end+3;continue;
  }
  if(source.startsWith('<!',at)||source.startsWith('<?',at))fail();
  if(source.startsWith('</',at)){
   at+=2;const close=name();ws();if(source[at++]!=='>')fail();
   if(stack.pop()?.name!==close)fail();continue;
  }
  at++;const tag=name(),node:XNode={name:tag,attrs:new Map(),children:[]};
  if(++nodes>4096||stack.length>=64)fail(true);
  if(stack.length)stack.at(-1)!.children.push(node);else{if(root)fail();root=node;}
  let self=false;
  for(;;){
   tick();const start=at;ws();
   if(source.startsWith('/>',at)){at+=2;self=true;break;}
   if(source[at]==='>'){at++;break;}
   if(at===start||at>=source.length||node.attrs.size>=64)fail();
   const key=name();if(key==='xmlns')fail(true);if(node.attrs.has(key))fail();
   ws();if(source[at++]!=='=')fail();ws();const quote=source[at++];
   if(quote!=='"'&&quote!=="'")fail();const end=source.indexOf(quote!,at);if(end<0)fail();
   const raw=source.slice(at,end);if(raw.includes('<'))fail();node.attrs.set(key,decode(raw.replace(/[\t\n]/g,' '),tick));at=end+1;
  }
  if(!self)stack.push(node);
 }
 if(!root||stack.length)fail();return root!;
}
type Step={desc:boolean;kind:'element'|'attribute'|'text';name:string;index?:number;attr?:{name:string;value:string}};
function parsePath(path:string):Step[]{
 if(!path||path.length>2048||!path.startsWith('/'))fail(true);
 const result:Step[]=[];let i=0;
 while(i<path.length){
  if(path[i++]!=='/')fail(true);const desc=path[i]==='/';if(desc)i++;
  const start=i;let bracket=0,quote='';
  for(;i<path.length;i++){
   const c=path[i]!;
   if(quote){if(c===quote)quote='';continue;}
   if(c==='"'||c==="'"){quote=c;continue;}
   if(c==='[')bracket++;else if(c===']')bracket--;else if(c==='/'&&bracket===0)break;
   if(bracket<0||bracket>1)fail(true);
  }
  if(quote||bracket)fail(true);
  const token=path.slice(start,i);
  if(token==='text()'){result.push({desc,kind:'text',name:''});}
  else if(/^@[A-Za-z_][\w.-]*$/.test(token)){result.push({desc,kind:'attribute',name:token.slice(1)});}
  else{
   const m=/^(\*|[A-Za-z_][\w.-]*)(?:\[(.+)\])?$/.exec(token);if(!m)fail(true);
   const step:Step={desc,kind:'element',name:m![1]!},predicate=m![2];
   if(predicate!==undefined){
    if(/^[1-9]\d{0,5}$/.test(predicate))step.index=Number(predicate);
    else{
     const p=/^@([A-Za-z_][\w.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')$/.exec(predicate);
     if(!p)fail(true);step.attr={name:p![1]!,value:p![2]??p![3]!};
    }
   }
   result.push(step);
  }
  if(result.length>32)fail(true);
 }
 if(result.slice(0,-1).some(s=>s.kind!=='element'))fail(true);
 return result;
}
const elements=(node:XNode)=>node.children.filter((n):n is XNode=>typeof n!=='string');
function textOf(node:XNode,tick:Tick):string{
 let result='';for(const child of node.children){tick();result+=typeof child==='string'?child:textOf(child,tick);}return result;
}
export function filterXml(xml:string,path:string,tick:Tick,limit:number):CalculationArray|Invalid|Unsupported{
 try{
  const root=parse(xml,tick),steps=parsePath(path.trim()),document:XNode={name:'',attrs:new Map(),children:[root]};
  let contexts:XNode[]=[document],output:string[]|undefined;
  for(const step of steps){
   const next:XNode[]=[],seen=new Set<XNode>(),visited=new Set<XNode>();
   const add=(v:XNode)=>{if(!seen.has(v)){seen.add(v);next.push(v);}};
   const visit=(parent:XNode)=>{
    tick();if(visited.has(parent))return;visited.add(parent);
    if(step.kind==='text'||step.kind==='attribute'){
     output??=[];if(parent!==document&&step.kind==='attribute'){const v=parent.attrs.get(step.name);if(v!==undefined)output.push(v);}
     for(const child of parent.children){tick();if(typeof child==='string'){if(parent!==document&&step.kind==='text')output.push(child);}else if(step.desc)visit(child);}
    }else{
     let position=0;
     for(const child of elements(parent)){
      tick();if((step.name==='*'||step.name===child.name)&&(!step.attr||child.attrs.get(step.attr.name)===step.attr.value)){
       position++;if(step.index===undefined||position===step.index)add(child);
      }
      if(step.desc)visit(child);
     }
    }
   };
   for(const c of contexts)visit(c);
   contexts=next;
  }
  const strings=output??contexts.map(n=>textOf(n,tick));
  if(!strings.length)return invalid();
  checkArraySize(strings.length,1,limit);
  const values:Scalar[]=[];
  for(const s of strings){
   tick();if(s.length>32767)return invalid();
   // Canonical finite decimals are numerical worksheet values. Ambiguous
   // locale-dependent date/number text remains text, not a host parse.
   const numeric=/^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)&&Number.isFinite(Number(s));
   values.push(numeric?{kind:'number',value:Number(s)}:{kind:'string',value:s});
  }
  return {rows:values.length,columns:1,values};
 }catch(e){if(e instanceof XMLFailure)return e.unsupported?unknown():invalid();throw e;}
}
