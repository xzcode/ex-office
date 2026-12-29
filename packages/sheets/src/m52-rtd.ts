// SPDX-License-Identifier: MIT
/** Offline workbook cache for explicitly attached local JSON feeds.
 * Live attachment is a desktop capability; calculation has no filesystem access. */
import {assert,isLocalRtdName,validateLocalRtdFeed,LOCAL_RTD_MAX_ENTRIES,LOCAL_RTD_MAX_TOPICS,type LocalRtdFeed,type LocalRtdScalar} from '@office-ex/contracts';
import {cloneData,type DocumentSnapshot,type DocumentCommand,type Cell} from '@office-ex/core';
import {resolveDefinedName} from './defined-names.js';
import {parseFormula} from './formula.js';
import {setCells,overlap,type CellEdit,type CellRange} from './commands.js';
import type {CalculatedValue} from './calculation.js';
import type {CubeRangeReader} from './m52-cube.js';
export const LOCAL_RTD_PROGID='EXOffice.LocalFeed';
const err=(value:Extract<CalculatedValue,{kind:'error'}>['value']):CalculatedValue=>({kind:'error',value});
const str=(value:string):CalculatedValue=>({kind:'string',value});
const headers=(n:number)=>[...Array.from({length:n},(_,i)=>'Topic'+(i+1)),'Value'];
const headerMatches=(row:readonly CalculatedValue[],n:number)=>row.length===n+1&&row.every((v,i)=>v.kind==='string'&&v.value===headers(n)[i]);
const scalar=(v:LocalRtdScalar):CalculatedValue=>v===null?{kind:'blank'}:typeof v==='string'?str(v):typeof v==='boolean'?{kind:'boolean',value:v}:{kind:'number',value:v};
export function lookupLocalRtd(args:readonly CalculatedValue[],read:CubeRangeReader,tick:()=>void):CalculatedValue|{kind:'unsupported'}{
 for(const a of args)if(a.kind==='error')return a;
 const [prog,server,feed,...topics]=args;
 if(prog?.kind!=='string')return err('#VALUE!');
 if(prog.value.toLowerCase()!==LOCAL_RTD_PROGID.toLowerCase()||server?.kind!=='blank'&&!(server?.kind==='string'&&server.value===''))return {kind:'unsupported'};
 if(args.length<4||args.length>LOCAL_RTD_MAX_TOPICS+3)return err('#VALUE!');
 if(feed?.kind!=='string'||!isLocalRtdName(feed.value)||topics.some(t=>t.kind!=='string'||!t.value||t.value.length>255))return err('#VALUE!');
 const rows=read('EXRTD_'+feed.value);
 if(rows==='unsupported')return {kind:'unsupported'};
 if(!rows)return err('#N/A');
 if(rows.length<2||rows.length>LOCAL_RTD_MAX_ENTRIES+1||!headerMatches(rows[0]!,topics.length))return err('#VALUE!');
 const seen=new Set<string>(),wanted=JSON.stringify(topics.map(t=>t.kind==='string'?t.value:''));let found:CalculatedValue|undefined;
 for(const row of rows.slice(1)){
  tick();if(row.every(v=>v.kind==='blank'))continue;
  if(row.length!==topics.length+1||row.slice(0,-1).some(v=>v.kind!=='string'||!v.value||v.value.length>255))return err('#VALUE!');
  const key=JSON.stringify(row.slice(0,-1).map(v=>v.kind==='string'?v.value:''));
  if(seen.has(key))return err('#VALUE!');seen.add(key);
  if(key===wanted)found=row.at(-1)!;
 }
 return found?.kind==='blank'?str(''):found??err('#N/A');
}
export interface LocalRtdPlan {readonly name:string;readonly sheetId:string;readonly range:CellRange;readonly binding:string;readonly command?:DocumentCommand}
export function planLocalRtdFeed(snapshot:DocumentSnapshot,input:LocalRtdFeed):LocalRtdPlan{
 const feed=validateLocalRtdFeed(input),book=snapshot.document;
 assert(book.kind==='sheets','invalid','RTD requires a workbook');
 const name='EXRTD_'+feed.name,def=resolveDefinedName(book,name);
 assert(def,'unsupported','Create a workbook-scoped named RTD cache range before connecting: '+name);
 const ast=parseFormula(def.source);
 assert(ast.kind==='range','unsupported','RTD cache must be an absolute rectangular range');
 const a=ast.start,b=ast.end;
 assert(a.sheet&&b.sheet&&a.sheet.toLowerCase()===b.sheet.toLowerCase()&&a.rowAbsolute&&a.columnAbsolute&&b.rowAbsolute&&b.columnAbsolute,'unsupported','RTD cache requires an absolute range on one worksheet');
 const sheet=book.sheets.find(s=>s.name.toLowerCase()===a.sheet!.toLowerCase());assert(sheet,'invalid','RTD cache worksheet missing');
 const range={row:Math.min(a.row,b.row),column:Math.min(a.column,b.column),rowCount:Math.abs(a.row-b.row)+1,columnCount:Math.abs(a.column-b.column)+1};
 assert(range.columnCount===feed.topicCount+1&&range.rowCount>=Math.max(2,feed.entries.length+1)&&range.rowCount<=LOCAL_RTD_MAX_ENTRIES+1,'limit','RTD cache capacity or topic count mismatch');
 // A dedicated literal-only source worksheet excludes formula spill areas.
 // Never bypass sheet protection, validation, merge, pivot or table ownership.
 assert(!sheet.protection&&!sheet.pivot&&!sheet.dataValidations?.length&&!sheet.autoFilter&&!sheet.tables?.some(t=>overlap(t.range,range))&&!sheet.merges.some(m=>overlap(m,range))&&!Object.values(sheet.cells).some(c=>c.value.kind==='formula'),'unsupported','RTD cache must be on an unprotected literal-data worksheet without validation, filters, or overlapping tables/merges');
 const read=(row:number,col:number)=>sheet.cells[(range.row+row)+':'+(range.column+col)];
 assert(headers(feed.topicCount).every((h,i)=>{const v=read(0,i)?.value;return v?.kind==='string'&&v.value===h;}),'invalid','RTD cache headers must be Topic1, Topic2, …, Value');
 const edits:CellEdit[]=[];
 const plain=(v:CalculatedValue)=>v.kind==='blank'||v.kind==='string'&&!v.phonetic||v.kind==='number'||v.kind==='boolean'||v.kind==='error';
 const same=(a:CalculatedValue,b:CalculatedValue)=>a.kind===b.kind&&(a.kind==='blank'||'value'in a&&'value'in b&&Object.is(a.value,b.value));
 for(let r=1;r<range.rowCount;r++){
  const existing=Array.from({length:range.columnCount},(_,c)=>read(r,c));
  const values=existing.map(c=>c?.value??{kind:'blank' as const});
  assert(values.every(v=>v.kind!=='formula'&&plain(v))&&existing.every(c=>!c?.richText),'unsupported','RTD cache contains unsupported source metadata');
  if(values.some(v=>v.kind!=='blank'))assert(values.slice(0,-1).every(v=>v.kind==='string'&&v.value.length>0),'invalid','RTD cache contains unrelated source values');
  const entry=feed.entries[r-1],next=entry?[...entry.topics.map(str),scalar(entry.value)]:Array.from({length:range.columnCount},()=>({kind:'blank' as const}));
  for(let c=0;c<range.columnCount;c++){
   const old=values[c]!,v=next[c]!;
   if(old.kind!=='formula'&&same(old,v))continue;
   const cell=existing[c],rest=cell?cloneData(cell):undefined;
   const updated:Cell=rest?{...rest,value:v}:{value:v};
   edits.push({row:range.row+r,column:range.column+c,cell:v.kind==='blank'&&Object.keys(updated).length===1?null:updated});
  }
 }
 const binding=JSON.stringify([name.toLowerCase(),sheet.id,range.row,range.column,range.rowCount,range.columnCount]);
 return {name,sheetId:sheet.id,range,binding,...edits.length?{command:setCells(snapshot,sheet.id,edits)}:{}};
}

