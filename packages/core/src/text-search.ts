// SPDX-License-Identifier: MIT
/** Literal text search, never evaluates document text or user regex syntax. */
import {assert,assertUnicode,graphemeBoundaries} from '@office-ex/contracts';
import type {DocumentCommand,DocumentSnapshot,DeepReadonly,PatchOperation,ModelPath} from './session.js';
import {patchCommand} from './session.js';
import {cloneData,type Inline,type TextRun} from './model.js';
import {inlineText,OBJECT_REPLACEMENT} from './writer-text.js';

export interface TextSearchOptions {query:string;matchCase?:boolean}
export interface TextMatch {start:number;end:number}
export interface DocumentTextHit extends TextMatch {key:string;ownerId:string;text:string;location:number;slideId?:string;tableRow?:number;tableColumn?:number}
export interface TextReplacePlan {command?:DocumentCommand;changed:number}
export const MAX_TEXT_MATCHES=10000;
export function validateTextSearch(options:TextSearchOptions):void{
 assert(typeof options.query==='string'&&options.query.length>0&&options.query.length<=256&&!/[\r\n\t\uFFFC]/.test(options.query),'invalid','Find text must be 1–256 ordinary characters');
 assertUnicode(options.query);
}
export function validateTextReplacement(replacement:string):void{
 assert(typeof replacement==='string'&&replacement.length<=32767&&!/[\r\n\t\uFFFC]/.test(replacement),'invalid','Replacement must be ordinary text within the supported length');
 assertUnicode(replacement);
}
export function literalTextMatches(text:string,options:TextSearchOptions):TextMatch[]{
 validateTextSearch(options);
 const regex=new RegExp(options.query.replace(/[.*+?^$(){}|[\]\\]/g,'\\$&'),options.matchCase?'gu':'giu');
 const bounds=new Set(graphemeBoundaries(text)),hits:TextMatch[]=[];
 for(const m of text.matchAll(regex)){
  const start=m.index!,end=start+m[0].length;
  if(!bounds.has(start)||!bounds.has(end)||m[0].includes(OBJECT_REPLACEMENT))continue;
  hits.push({start,end});
  assert(hits.length<=MAX_TEXT_MATCHES,'limit','Search result budget exceeded; narrow the query');
 }
 return hits;
}
export function appendTextHits(out:DocumentTextHit[],text:string,options:TextSearchOptions,owner:Omit<DocumentTextHit,'key'|'start'|'end'|'text'>,keyPrefix:string):void{
 for(const m of literalTextMatches(text,options)){
  out.push({...owner,...m,key:keyPrefix+':'+m.start+':'+m.end,text:text.slice(Math.max(0,m.start-40),Math.min(text.length,m.end+80))});
  assert(out.length<=MAX_TEXT_MATCHES,'limit','Search result budget exceeded; narrow the query');
 }
}
/** A single forward walk through rich runs. Unmatched pieces keep their
 * original formatting and IDs where possible. Insertions inherit the first
 * matched character's run, and all non-text inline objects stay atomic. */
export function replaceInlineMatches(runs:readonly DeepReadonly<Inline>[],matches:readonly TextMatch[],replacement:string,newId:()=>string):Inline[]{
 validateTextReplacement(replacement);
 const out:Inline[]=[];const used=new Set<string>();
 let i=0,at=0,cursor=0;
 const append=(run:DeepReadonly<Inline>,text?:string)=>{
  const prior=out.at(-1);
  // Adjacent pieces of the same original text run can be joined without
  // fragmenting its model identity.
  if(text!==undefined&&prior?.type==='text'&&prior.id===run.id){prior.text+=text;return;}
  const id=used.has(run.id)?newId():run.id;used.add(id);
  if(run.type==='text'){if(text!==undefined)out.push({...cloneData(run),id,text});}
  else out.push({...cloneData(run),id});
 };
 const advance=(end:number,copy:boolean)=>{
  while(i<runs.length&&cursor<end){
   const run=runs[i]!,length=inlineText(run).length,stop=at+length;
   if(stop<=cursor){if(copy&&length===0&&run.type==='text')append(run,'');at=stop;i++;continue;}
   const to=Math.min(stop,end);
   if(copy){
    if(run.type==='text')append(run,run.text.slice(cursor-at,to-at));
    else {assert(cursor===at&&to===stop,'invalid','Cannot split inline object');append(run);}
   }else assert(run.type==='text','unsupported','Replacement crosses an inline object');
   cursor=to;
   if(cursor===stop){at=stop;i++;}
  }
  assert(cursor===end,'invalid','Replacement range exceeds text');
 };
 const total=runs.reduce((n,r)=>n+inlineText(r).length,0);
 for(const match of matches){
  assert(match.start>=cursor&&match.end>match.start&&match.end<=total,'invalid','Invalid text match range');
  advance(match.start,true);
  while(i<runs.length&&at+inlineText(runs[i]!).length<=cursor){const run=runs[i]!;if(run.type==='text'&&!run.text.length)append(run,'');at+=inlineText(run).length;i++;}
  const inherited=runs[i];assert(inherited?.type==='text','unsupported','Replacement is not ordinary text');
  if(replacement)append(inherited,replacement);
  advance(match.end,false);
 }
 advance(total,true);
 for(;i<runs.length;i++){const run=runs[i]!;if(run.type==='text'&&!run.text.length)append(run,'');}
 if(!out.length){
  const first=runs.find((r):r is DeepReadonly<TextRun>=>r.type==='text');
  out.push(first?{...cloneData(first),text:''}:{id:newId(),type:'text',text:''});
 }
 return out;
}
export function textReplacementCommand(snapshot:DocumentSnapshot,feature:'WRT-03'|'SLD-02',edits:readonly {path:ModelPath;value:unknown}[],changed:number):TextReplacePlan{
 assert(edits.length<=MAX_TEXT_MATCHES,'limit','Replacement operation budget exceeded');
 if(!changed)return {changed:0};
 const operations:PatchOperation[]=edits.map(e=>({op:'set',path:e.path,value:e.value}));
 return {changed,command:patchCommand(snapshot,feature,operations)};
}
