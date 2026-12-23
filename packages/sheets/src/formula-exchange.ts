// SPDX-License-Identifier: MIT
import {assert} from '@office-ex/contracts';
import {FUTURE_FUNCTIONS,canonicalFunctionName,formulaLocalName,isFormulaLocalName,parseFormula} from './formula.js';

const futureNames=new Set<string>(FUTURE_FUNCTIONS);
interface SourceToken {kind:'word'|'quoted'|'string'|'number'|'error'|'symbol';text:string;start:number;end:number}
interface Edit {start:number;end:number;text:string}
interface TokenRange {start:number;end:number}

/** A source-span scanner, not a serializer. In particular, decimal spelling,
 * whitespace, quote escaping and the case of ordinary calls are retained. */
function scan(source:string):{tokens:SourceToken[];pairs:Map<number,number>} {
 const tokens:SourceToken[]=[],pairs=new Map<number,number>(),stack:number[]=[];
 for(let at=0;at<source.length;){
  const start=at,ch=source[at]!;
  if(/\s/u.test(ch)){at++;continue;}
  let kind:SourceToken['kind']='symbol';
  if(ch==='"'||ch==="'"){
   kind=ch==='"'?'string':'quoted';at++;
   while(at<source.length){if(source[at++]!==ch)continue;if(source[at]===ch){at++;continue;}break;}
  }else if(/[\p{L}_$\\]/u.test(ch)){
   kind='word';at++;while(at<source.length&&/[\p{L}\p{N}_.$\\]/u.test(source[at]!))at++;
  }else{
   const number=/^(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/.exec(source.slice(at));
   const error=ch==='#'?/^(?:#NULL!|#DIV\/0!|#VALUE!|#REF!|#NAME\?|#NUM!|#N\/A|#SPILL!|#CALC!)/i.exec(source.slice(at)):null;
   if(number){kind='number';at+=number[0].length;}
   else if(error){kind='error';at+=error[0].length;}
   else at++;
  }
  const text=source.slice(start,at),index=tokens.length;
  tokens.push({kind,text,start,end:at});
  if(kind!=='symbol')continue;
  if(['(','{','['].includes(text))stack.push(index);
  else if([')','}',']'].includes(text)){
   const open=stack.at(-1),expected=text===')'?'(':text==='}'?'{':'[';
   if(open!==undefined&&tokens[open]!.text===expected){stack.pop();pairs.set(open,index);pairs.set(index,open);}
  }
 }
 return{tokens,pairs};
}

/** Only the native namespace spelling differs for these worksheet functions. */
function nativeFunction(name:string):string{return (name==='FILTER'||name==='SORT'?'_xlfn._xlws.':'_xlfn.')+name;}
function localSpelling(name:string,native:boolean):string {
 const prefixed=/^_xlpm\./i.test(name);
 if(native)return prefixed?name:'_xlpm.'+name;
 // Removing one prefix from a double-prefixed name would change the identity
 // formulaLocalName sees and can merge two distinct bindings. Keep it opaque.
 return prefixed&&!/^_xlpm\./i.test(name.slice(6))?name.slice(6):name;
}

/** MS-XLSX 2.2.3 Formulas; MS-XLSB Ftab's LET/LAMBDA parameter-name grammar.
 * https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0
 * https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/90a52fcb-ce63-497f-a3d3-173c42d82242
 * XlsxWriter's independently produced XML confirms worksheet prefixes,
 * _xlpm LAMBDA names and _xlfn.ANCHORARRAY. No producer code is used here. */
function exchange(source:string,native:boolean):string {
 const {tokens,pairs}=scan(source),edits:Edit[]=[];
 let semantic=false;
 try{parseFormula(source);semantic=true;}catch{/* Preserve unsupported source syntax; only known call tokens can change. */}
 const change=(token:SourceToken,text:string)=>{if(text!==token.text)edits.push({start:token.start,end:token.end,text});};
 const textOf=(range:TokenRange)=>range.start<range.end?source.slice(tokens[range.start]!.start,tokens[range.end-1]!.end):'';
 const isReference=(range:TokenRange):boolean=>{
  try{return parseFormula('='+textOf(range)).kind==='reference';}catch{return false;}
 };
 const argumentsOf=(open:number,close:number):TokenRange[]=>{
  if(open+1===close)return[];
  const ranges:TokenRange[]=[];let start=open+1;
  for(let at=start;at<close;at++){
   const token=tokens[at]!,paired=pairs.get(at);
   if(['(','{','['].includes(token.text)&&paired!==undefined&&paired>at){at=paired;continue;}
   if(token.kind==='symbol'&&token.text===','){ranges.push({start,end:at});start=at+1;}
  }
  ranges.push({start,end:close});return ranges;
 };
 const declaration=(range:TokenRange,lambda:boolean):SourceToken|undefined=>{
  let {start,end}=range;
  while(tokens[start]?.text==='('&&pairs.get(start)===end-1){start++;end--;}
  const token=tokens[start];
  return end===start+1&&token?.kind==='word'&&isFormulaLocalName(token.text,lambda)?token:undefined;
 };

 // A1# has a reference operand in the current AST. Never reinterpret error
 // literals, strings, global names, ranges or unsupported structured syntax.
 if(native&&semantic)for(let at=0;at<tokens.length;at++){
  const hash=tokens[at]!;
  if(hash.kind!=='symbol'||hash.text!=='#')continue;
  let start=at-1;
  if(tokens[start]?.text===')')start=pairs.get(start)??start;
  else if(tokens[start-1]?.text==='!'&&(tokens[start-2]?.kind==='word'||tokens[start-2]?.kind==='quoted'))start-=2;
  if(start>=0&&isReference({start,end:at}))edits.push({start:tokens[start]!.start,end:hash.end,text:'_xlfn.ANCHORARRAY('+source.slice(tokens[start]!.start,hash.start)+')'});
 }

 const walk=(from:number,to:number,scope:ReadonlySet<string>,depth:number):void=>{
  assert(depth<=256,'limit','Formula exchange depth exceeded');
  for(let at=from;at<to;at++){
   const token=tokens[at]!;
   // A structured-reference label or array string is never a binding use.
   if(token.kind==='symbol'&&['[','{'].includes(token.text)){
    const close=pairs.get(at);if(close!==undefined&&close>at){at=close;continue;}
   }
   if(token.kind!=='word')continue;
   if(tokens[at+1]?.text==='!'||tokens[at-1]?.text==='!')continue;
   const canonical=canonicalFunctionName(token.text),known=futureNames.has(canonical);
   const explicitBuiltin=known&&/^_xlfn\./i.test(token.text);
   const bound=semantic&&!explicitBuiltin&&scope.has(formulaLocalName(token.text));
   const open=at+1,close=tokens[open]?.text==='('?pairs.get(open):undefined;
   if(tokens[open]?.text!=='('){if(bound)change(token,localSpelling(token.text,native));continue;}
   if(bound)change(token,localSpelling(token.text,native));
   else if(known){
    // A native built-in with the same name as a local function must keep its
    // explicit marker on import; otherwise it becomes a call to the binding.
    const keepBuiltin=!native&&explicitBuiltin&&scope.has(canonical);
    if(!keepBuiltin)change(token,native?nativeFunction(canonical):canonical);
   }
   if(close===undefined||close>=to)continue;
   const args=argumentsOf(open,close);
   if(!native&&semantic&&!bound&&token.text.toUpperCase()==='_XLFN.ANCHORARRAY'&&args.length===1&&isReference(args[0]!)){
    edits.push({start:token.start,end:tokens[close]!.end,text:source.slice(tokens[open]!.end,tokens[close]!.start)+'#'});
    at=close;continue;
   }
   if(semantic&&!bound&&canonical==='LET'&&args.length>=3&&args.length%2===1){
    const declarations=args.filter((_,i)=>i<args.length-1&&i%2===0).map(range=>declaration(range,false));
    if(declarations.every((item):item is SourceToken=>!!item)){
     const inner=new Set(scope);
     for(let i=0;i<declarations.length;i++){
      const name=declarations[i]!,value=args[i*2+1]!;
      change(name,localSpelling(name.text,native));
      walk(value.start,value.end,inner,depth+1);
      inner.add(formulaLocalName(name.text));
     }
     const body=args.at(-1)!;walk(body.start,body.end,inner,depth+1);at=close;continue;
    }
   }
   if(semantic&&!bound&&canonical==='LAMBDA'&&args.length>=1){
    const declarations=args.slice(0,-1).map(range=>declaration(range,true));
    if(declarations.every((item):item is SourceToken=>!!item)){
     const inner=new Set(scope);
     for(const name of declarations){change(name,localSpelling(name.text,native));inner.add(formulaLocalName(name.text));}
     const body=args.at(-1)!;walk(body.start,body.end,inner,depth+1);at=close;continue;
    }
   }
   for(const arg of args)walk(arg.start,arg.end,scope,depth+1);
   at=close;
  }
 };
 walk(0,tokens.length,new Set(),0);
 edits.sort((a,b)=>a.start-b.start||a.end-b.end);
 let out='',cursor=0;
 for(const edit of edits){assert(edit.start>=cursor,'unsupported','Overlapping formula exchange spans');out+=source.slice(cursor,edit.start)+edit.text;cursor=edit.end;}
 return out+source.slice(cursor);
}

/** Known native function names, spill references and lexical binding tokens. */
export function formulaToXlsx(source:string):string{return exchange(source,true);}
/** Original package bytes remain owned by the source-preserving adapter. */
export function formulaFromXlsx(source:string):string{return exchange(source,false);}
