// SPDX-License-Identifier: MIT
import {FORMULA_ALIASES,formulaSeparators,columnNumber,type ParseFormulaOptions} from './formula.js';
import {availableFormulaFunctions,formulaFunctionInfo,type FormulaFunctionInfo} from './function-catalog.js';
export interface FormulaTextEdit{readonly source:string;readonly selectionStart:number;readonly selectionEnd:number;}
export interface FormulaCompletion{readonly info:FormulaFunctionInfo;readonly name:string;}
export interface FormulaAssistance {
 readonly unknownFunction?:string;
 readonly completion?:{readonly start:number;readonly end:number;readonly prefix:string;readonly items:readonly FormulaCompletion[]};
 readonly call?:{readonly info:FormulaFunctionInfo;readonly name:string;readonly argument:number;readonly open:number};
}
interface Token{kind:'word'|'literal'|'symbol';text:string;start:number;end:number;closed?:boolean;}
type AssistanceOptions=Pick<ParseFormulaOptions,'mode'|'locale'>;
const wordChar=/[\p{L}\p{N}_.$\\]/u;
/** Tolerant lexer for a draft: it does not parse, execute or repair a formula. */
function tokens(source:string):Token[]{
 const result:Token[]=[];
 for(let i=1;i<source.length;){const start=i,c=source[i]!;
  if(/\s/u.test(c)){i++;continue;}
  if(c==='"'||c==="'"){let closed=false;i++;while(i<source.length){if(source[i++]===c){if(source[i]===c){i++;continue;}closed=true;break;}}result.push({kind:'literal',text:source.slice(start,i),start,end:i,closed});continue;}
  if(wordChar.test(c)){i++;while(i<source.length&&wordChar.test(source[i]!))i++;result.push({kind:'word',text:source.slice(start,i),start,end:i});continue;}
  result.push({kind:'symbol',text:c,start,end:++i});
 }
 return result;
}
function aliasTable(options:AssistanceOptions):Readonly<Record<string,string>>{return options.mode==='regional'?FORMULA_ALIASES[(options.locale??'en-US').split('-')[0]!]??{}:{};}
export function formulaFunctionInputName(name:string,options:AssistanceOptions={}):string{return Object.entries(aliasTable(options)).find(([,canonical])=>canonical===name)?.[0]??name;}
export function getFormulaAssistance(source:string,caret:number,options:AssistanceOptions={}):FormulaAssistance{
 if(!source.startsWith('=')||source.length>8192||!Number.isInteger(caret)||caret<1||caret>source.length)return{};
 const all=tokens(source),aliases=aliasTable(options),separator=options.mode==='regional'?formulaSeparators(options.locale??'en-US').argument:',';
 if(all.some(t=>t.kind==='literal'&&t.start<caret&&(caret<t.end||!t.closed&&caret===t.end)))return{};
 const stack:{name?:string;info?:FormulaFunctionInfo;argument:number;open:number}[]=[];
 for(let i=0;i<all.length;i++){const t=all[i]!;if(t.start>=caret)break;
  if(t.kind!=='symbol')continue;
  if(t.text==='('){const before=all[i-1],name=before?.kind==='word'?before.text.toUpperCase():undefined;stack.push({name,info:name?formulaFunctionInfo(aliases[name]??name):undefined,argument:0,open:t.start});}
  else if(t.text===')')stack.pop();
  else if(t.text===separator&&stack.length)stack[stack.length-1]!.argument++;
 }
 const active=[...stack].reverse().find(c=>c.name);
 const unknownFunction=active?.name&&!active.info?active.name:undefined;
 const call=active?.info?{info:active.info,name:active.name!,argument:active.argument,open:active.open}:undefined;
 const tokenIndex=all.findIndex(t=>t.kind==='word'&&t.start<caret&&caret<=t.end),token=all[tokenIndex];
 let completion:FormulaAssistance['completion'];
 if(token){const prefix=source.slice(token.start,caret).toUpperCase(),before=all[tokenIndex-1],after=all[tokenIndex+1];
  const canName=/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(prefix)&&!/[0-9]$/.test(prefix)&&before?.text!=='!'&&after?.text!=='!'&&before?.text!==':'&&after?.text!==':'&&(!before||before.kind==='symbol'&&['=','+','-','*','/','^','&','(',separator,'<','>'].includes(before.text));
  if(canName){const items=availableFormulaFunctions().flatMap(info=>{const regional=formulaFunctionInputName(info.name,options);return [info.name,...regional!==info.name?[regional]:[]].filter(name=>name.startsWith(prefix)).map(name=>({info,name}));}).sort((a,b)=>a.name.localeCompare(b.name,'en'));
   if(items.length)completion={start:token.start,end:token.end,prefix,items};
  }
 }
 return{...(call?{call}:{}),...(completion?{completion}:{}),...(unknownFunction?{unknownFunction}:{})};
}
/** Complete only the token at the caret, retaining the rest of an in-progress expression. */
export function completeFormulaFunction(source:string,caret:number,name:string,options:AssistanceOptions={}):FormulaTextEdit|undefined{
 const state=getFormulaAssistance(source,caret,options),candidate=state.completion?.items.find(c=>c.name===name);
 if(!state.completion||!candidate)return;
 const {start,end}=state.completion,tail=source.slice(end),space=tail.match(/^\s*/)?.[0].length??0,hasParenthesis=tail[space]==='(';
 const next=source.slice(0,start)+name+(hasParenthesis?'':'(')+tail,position=start+name.length+(hasParenthesis?space+1:1);
 return{source:next,selectionStart:position,selectionEnd:position};
}
/** Insert an empty call at the selected edit location; confirmation remains the caller's transaction. */
export function insertFormulaFunction(source:string,start:number,end:number,name:string,options:AssistanceOptions={}):FormulaTextEdit|undefined{
 const canonical=aliasTable(options)[name.toUpperCase()]??name.toUpperCase(),info=formulaFunctionInfo(canonical);if(!info)return;
 if(!source.startsWith('=')){source='=';start=end=1;}
 start=Math.max(1,Math.min(source.length,start));end=Math.max(start,Math.min(source.length,end));
 const inputName=formulaFunctionInputName(info.name,options),complete=start===end?completeFormulaFunction(source,start,inputName,options):undefined;if(complete)return complete;
 const next=source.slice(0,start)+inputName+'()'+source.slice(end),position=start+inputName.length+1;
 return{source:next,selectionStart:position,selectionEnd:position};
}
export function cycleFormulaReferences(source:string,start:number,end=start):FormulaTextEdit|undefined{
 if(!source.startsWith('=')||source.length>8192||!Number.isInteger(start)||!Number.isInteger(end)||start<1||end<start||end>source.length)return;
 const all=tokens(source),changes:{start:number;end:number;text:string}[]=[];
 for(let i=0;i<all.length;i++){const t=all[i]!;if(t.kind!=='word'||all[i+1]?.text==='!')continue;
  const m=/^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)$/.exec(t.text);if(!m)continue;
  try{columnNumber(m[2]!);}catch{continue;}if(Number(m[4])>1048576)continue;
  if(start===end?!(t.start<=start&&start<=t.end):!(t.start<end&&start<t.end))continue;
  const col=!!m[1],row=!!m[3],newCol=!col&&!row||!col&&row,newRow=!col&&!row||col&&row;
  changes.push({start:t.start,end:t.end,text:(newCol?'$':'')+m[2]+(newRow?'$':'')+m[4]});
 }
 if(!changes.length)return;
 let next=source;for(const change of changes.slice().reverse())next=next.slice(0,change.start)+change.text+next.slice(change.end);
 const adjust=(pos:number)=>{let delta=0;for(const change of changes){if(pos>=change.end)delta+=change.text.length-(change.end-change.start);else if(pos>change.start)return change.start+delta+Math.min(change.text.length,pos-change.start+(change.text.length-(change.end-change.start)));}return pos+delta;};
 return{source:next,selectionStart:adjust(start),selectionEnd:adjust(end)};
}
