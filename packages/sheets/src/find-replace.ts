// SPDX-License-Identifier: MIT
/** Literal Office-style search over sparse cell sources. Replacements are
 * regular document transactions, never direct mutations of source packages. */
import {assert} from '@office-ex/contracts';
import {cloneData,patchCommand,type Cell,type DocumentSnapshot,type DocumentCommand,type PatchOperation,type SheetRichRun,type DeepReadonly} from '@office-ex/core';
import {setCells,type CellEdit} from './commands.js';
import {parseCellInput} from './formatting.js';

export interface CellSearchOptions {
 query:string;
 /** Undefined searches the entire workbook, in sheet order. */
 sheetId?:string;
 matchCase?:boolean;
 wholeCell?:boolean;
 /** Optional projection exclusions; never persisted in the workbook. */
 excludedRows?:ReadonlyMap<string,ReadonlySet<number>>;
}
export interface CellSearchHit {
 sheetId:string;sheetName:string;row:number;column:number;
 text:string;replaceable:boolean;
}
export interface CellSearchResult {hits:CellSearchHit[];replaceable:number}
type ReadCell=DeepReadonly<Cell>;
const expression=(query:string,matchCase:boolean,global=false)=>{
 assert(typeof query==='string'&&query.length>0&&query.length<=256,'invalid','Find text must contain 1–256 characters');
 return new RegExp(query.replace(/[.*+?^$(){}|[\]\\]/g,'\\$&'),(global?'g':'')+(matchCase?'u':'iu'));
};
function workbook(snapshot:DocumentSnapshot){
 assert(snapshot.document.kind==='sheets','invalid','Expected a workbook');
 return snapshot.document;
}
function source(cell:ReadCell):string|undefined {
 const v=cell.value;
 if(v.kind==='blank')return undefined;
 if(v.kind==='formula')return v.source;
 if(v.kind==='boolean')return v.value?'TRUE':'FALSE';
 return String(v.value);
}
function matches(pattern:RegExp,text:string,whole:boolean):boolean {
 const found=pattern.exec(text);return !!found&&(!whole||(found.index===0&&found[0].length===text.length));
}
export function findCells(snapshot:DocumentSnapshot,options:CellSearchOptions):CellSearchResult {
 const book=workbook(snapshot),pattern=expression(options.query,!!options.matchCase);
 const sheets=options.sheetId===undefined?book.sheets:book.sheets.filter(s=>s.id===options.sheetId);
 assert(sheets.length>0,'invalid','Sheet does not exist');
 const hits:CellSearchHit[]=[];let replaceable=0;
 for(const sheet of sheets){
  const found:CellSearchHit[]=[];
  for(const [key,cell] of Object.entries(sheet.cells)){
   const text=source(cell);if(text===undefined||!matches(pattern,text,!!options.wholeCell))continue;
   const [row,column]=key.split(':').map(Number);
   if(options.excludedRows?.get(sheet.id)?.has(row!))continue;
   const editable=cell.value.kind==='string'||cell.value.kind==='number';
   found.push({sheetId:sheet.id,sheetName:sheet.name,row:row!,column:column!,text,replaceable:editable});
   if(editable)replaceable++;
  }
  found.sort((a,b)=>a.row-b.row||a.column-b.column);
  for(const hit of found)hits.push(hit);
 }
 return {hits,replaceable};
}
interface TextMatch {start:number;end:number}
function replacementRanges(text:string,options:CellSearchOptions):TextMatch[]{
 const ranges=[...text.matchAll(expression(options.query,!!options.matchCase,true))].map(m=>({start:m.index!,end:m.index!+m[0].length}));
 return options.wholeCell?ranges.filter(r=>r.start===0&&r.end===text.length):ranges;
}
function replaceText(text:string,ranges:TextMatch[],replacement:string):string{
 let result='',cursor=0;
 for(const r of ranges){result+=text.slice(cursor,r.start)+replacement;cursor=r.end;assert(result.length<=32767,'limit','Cell text length exceeded');}
 result+=text.slice(cursor);assert(result.length<=32767,'limit','Cell text length exceeded');return result;
}
/** Preserve original formatting on every unaffected substring, including
 * disjoint matches in different rich runs. Insertions inherit the first
 * matched character's run formatting. */
function replaceRich(runs:readonly DeepReadonly<SheetRichRun>[],ranges:TextMatch[],replacement:string):SheetRichRun[] {
 const offsets=runs.map(()=>0);let total=0;
 for(let i=0;i<runs.length;i++){offsets[i]=total;total+=runs[i]!.text.length;}
 const result:SheetRichRun[]=[];
 const append=(text:string,style:DeepReadonly<SheetRichRun>['style'])=>{
  if(!text)return;
  const last=result.at(-1);
  if(last&&JSON.stringify(last.style??{})===JSON.stringify(style??{}))last.text+=text;
  else result.push({text,...(style?{style:cloneData(style)}:{})});
  assert(result.length<=256,'limit','Rich cell run budget exceeded');
 };
 const copy=(start:number,end:number)=>{
  for(let i=0;i<runs.length;i++){
   const run=runs[i]!,offset=offsets[i]!,from=Math.max(start,offset),to=Math.min(end,offset+run.text.length);
   if(from<to)append(run.text.slice(from-offset,to-offset),run.style);
  }
 };
 let cursor=0;
 for(const r of ranges){
  copy(cursor,r.start);
  const i=runs.findIndex((run,index)=>r.start<offsets[index]!+run.text.length);
  append(replacement,runs[i]?.style);
  cursor=r.end;
 }
 copy(cursor,total);return result;
}
function replaceCell(cell:ReadCell,options:CellSearchOptions,replacement:string):Cell|undefined {
 if(cell.value.kind!=='string'&&cell.value.kind!=='number')return undefined;
 const text=String(cell.value.value),ranges=replacementRanges(text,options);
 if(!ranges.length)return undefined;
 const next=replaceText(text,ranges,replacement);if(next===text)return undefined;
 const out:Cell=cloneData(cell);
 if(next===''){out.value={kind:'blank'};delete out.richText;}
 else if(cell.value.kind==='number'){
  // Numeric replacements must still be numeric, rather than silently
  // changing dependencies into text or evaluating a new formula.
  const value=parseCellInput(next,{type:'number',mode:'canonical'});
  assert(value.kind==='number','invalid','Replacement must preserve numeric cell type');out.value=value;
 }else{
  out.value={kind:'string',value:next};
  if(cell.richText)out.richText=replaceRich(cell.richText,ranges,replacement);
 }
 return out;
}
export interface ReplaceCellsResult {command?:DocumentCommand;changed:number;skipped:number}
export function replaceFoundCells(snapshot:DocumentSnapshot,options:CellSearchOptions,replacement:string,target?:Pick<CellSearchHit,'sheetId'|'row'|'column'>):ReplaceCellsResult {
 assert(typeof replacement==='string'&&replacement.length<=32767,'limit','Replacement text length exceeded');
 const book=workbook(snapshot),{hits}=findCells(snapshot,options),bySheet=new Map<string,CellEdit[]>();let changed=0,skipped=0;
 for(const hit of hits){
  if(target&&(hit.sheetId!==target.sheetId||hit.row!==target.row||hit.column!==target.column))continue;
  if(!hit.replaceable){skipped++;continue;}
  const sheet=book.sheets.find(s=>s.id===hit.sheetId)!;
  const cell=replaceCell(sheet.cells[hit.row+':'+hit.column]!,options,replacement);
  if(!cell)continue;
  let edits=bySheet.get(hit.sheetId);if(!edits){edits=[];bySheet.set(hit.sheetId,edits);}
  edits.push({row:hit.row,column:hit.column,cell});changed++;
 }
 if(!changed)return {changed,skipped};
 const operations:PatchOperation[]=[];
 for(const [id,edits] of bySheet){
  const command=setCells(snapshot,id,edits);
  assert(command.type==='model.patch','internal','Expected cell patch');
  for(const operation of command.payload.operations)operations.push(operation);
 }
 assert(operations.length<=10000,'limit','Replacement operation budget exceeded; narrow the search');
 return {changed,skipped,command:patchCommand(snapshot,'SHT-02',operations)};
}
