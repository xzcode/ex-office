// SPDX-License-Identifier: MIT
/** Original bounded, revision-bound advanced data commands. Results are
 * ordinary worksheet cells, not opaque external-query/what-if definitions. */
import {assert,assertCellAddress,OfficeError} from '@office-ex/contracts';
import {cloneData,hasHiddenFormulas,canEditProtectedCell,type Cell,type CellValue,type DocumentSnapshot,type DocumentCommand,type DeepReadonly} from '@office-ex/core';
import {assertCellRange,inside,overlap,setCells,type CellEdit,type CellRange} from './commands.js';
import {WorkbookCalculator,type WorkbookSnapshot,type CalculatedValue} from './calculation.js';
type Sheet=WorkbookSnapshot['sheets'][number];
type Scalar=Exclude<CellValue,{kind:'formula'}>;
export interface DataArea {sheetId:string;range:CellRange}
export interface DataCell {sheetId:string;row:number;column:number}
export interface DataPlan {command:DocumentCommand;rows:readonly (readonly string[])[];affected:number;detail?:number}
const MAX=100000;
const blank:Scalar={kind:'blank'};
function book(s:DocumentSnapshot):WorkbookSnapshot{assert(s.document.kind==='sheets','invalid','Expected workbook');return s.document;}
function sheet(doc:WorkbookSnapshot,id:string):Sheet{const sh=doc.sheets.find(s=>s.id===id);assert(sh,'invalid','Unknown worksheet');return sh;}
const get=(sh:Sheet,r:number,c:number)=>sh.cells[r+':'+c];
const isBlank=(v:DeepReadonly<CellValue>|undefined)=>!v||v.kind==='blank';
function literal(sh:Sheet,r:number,c:number):Scalar{
 const v=get(sh,r,c)?.value??blank;assert(v.kind!=='formula','unsupported','This data tool requires literal source cells');return v;
}
function text(v:Scalar):string{return v.kind==='blank'?'':v.kind==='boolean'?(v.value?'TRUE':'FALSE'):String(v.value);}
function string(value:string):Scalar{assert(value.length<=32767,'limit','Data output text exceeds cell limit');return value.length?{kind:'string',value}:blank;}
function number(value:number):Scalar{assert(Number.isFinite(value),'limit','Data result exceeds finite number range');return {kind:'number',value};}
function readText(sh:Sheet,r:number,c:number):string{
 const v=literal(sh,r,c);assert(v.kind==='string'||v.kind==='blank','unsupported','Select literal text or blank cells');return text(v);
}
function plainRange(sh:Sheet,r:CellRange,writing:boolean){
 assertCellRange(r,MAX);
 assert(!sh.merges.some(m=>overlap(m,r)),'unsupported','Data range intersects merged cells');
 assert(!Object.entries(sh.rows).some(([key,d])=>d.hidden&&+key>=r.row&&+key<r.row+r.rowCount)&&!Object.entries(sh.columns).some(([key,d])=>d.hidden&&+key>=r.column&&+key<r.column+r.columnCount),'unsupported','Unhide the data range first');
 assert(!sh.autoFilter?.criteria.length,'unsupported','Clear the active filter first');
 assert(!sh.pivot||!overlap(sh.pivot.output,r),'unsupported','Data range intersects a pivot output');
 if(writing)assert(!sh.tables?.some(t=>overlap(t.range,r)),'unsupported','Convert the intersecting native table to a range first');
}
function withValue(prior:DeepReadonly<Cell>|undefined,value:Scalar):Cell|null{
 if(prior?.richText&&JSON.stringify(prior.value)!==JSON.stringify(value))throw new OfficeError('unsupported','Cannot replace rich text with a data tool; convert it to plain text first');
 const copy=cloneData(prior??{value:blank}) as Cell;copy.value=value;
 if(value.kind==='blank'&&Object.keys(copy).length===1)return null;
 return copy;
}
function resultPlan(s:DocumentSnapshot,sh:Sheet,edits:CellEdit[],preview:readonly (readonly string[])[],detail?:number):DataPlan{
 // Final authority still checks the same immutable command against protection,
 // data validation, pivot refresh and dynamic spill guards.
 for(const e of edits)assert(canEditProtectedCell(sh,e.row,e.column),'unsupported','Data output includes a locked cell');
 return {command:setCells(s,sh.id,edits),rows:preview.slice(0,12).map(r=>r.slice(0,12).map(v=>v.length>256?v.slice(0,256)+'…':v)),affected:edits.length,...detail!==undefined?{detail}:{}};
}
function writeMatrix(s:DocumentSnapshot,dest:DataCell,matrix:readonly (readonly Scalar[])[],overwrite=false,allowed?:CellRange,detail?:number):DataPlan{
 const doc=book(s),sh=sheet(doc,dest.sheetId);assert(matrix.length&&matrix[0]?.length,'invalid','Empty data output');
 const r={row:dest.row,column:dest.column,rowCount:matrix.length,columnCount:matrix[0]!.length};plainRange(sh,r,true);
 const edits:CellEdit[]=[];
 for(const [i,row]of matrix.entries()){
  assert(row.length===r.columnCount,'invalid','Ragged data output');
  for(const [j,v]of row.entries()){
   const rr=r.row+i,cc=r.column+j,prior=get(sh,rr,cc);
   if(JSON.stringify(prior?.value??blank)===JSON.stringify(v))continue;
   assert(overwrite||isBlank(prior?.value)||allowed&&inside(allowed,rr,cc),'conflict','Output would overwrite existing data');
   const cell=withValue(prior,v);edits.push({row:rr,column:cc,cell});
  }
 }
 return resultPlan(s,sh,edits,matrix.slice(0,12).map(row=>row.slice(0,12).map(text)),detail);
}
/** One-cell CSV-like parsing; quotes are recognized only at the start of a
 * field and escaped by doubled quotes. Malformed input is rejected atomically. */
export function splitDelimited(value:string,delimiter:string,quoted=true):string[]{
 assert(delimiter.length===1&&!['\r','\n','"'].includes(delimiter),'invalid','Choose a single-character delimiter');
 if(!quoted)return value.split(delimiter);
 const fields:string[]=[];let field='',inQuote=false,closed=false;
 for(let i=0;i<value.length;i++){
  const c=value[i]!;
  if(inQuote){if(c==='"'){if(value[i+1]==='"'){field+='"';i++;}else{inQuote=false;closed=true;}}else field+=c;continue;}
  if(c===delimiter){fields.push(field);field='';closed=false;continue;}
  assert(!closed,'invalid','Unexpected characters after quoted field');
  if(c==='"'){assert(!field.length,'invalid','Unexpected quote in unquoted field');inQuote=true;}
  else field+=c;
 }
 assert(!inQuote,'invalid','Unclosed quoted field');fields.push(field);return fields;
}
export type SplitMode={kind:'delimiter';delimiter:string;quoted:boolean}|{kind:'fixed';cuts:readonly number[]};
export function splitTextColumns(s:DocumentSnapshot,source:DataArea,dest:DataCell,mode:SplitMode,overwrite=false):DataPlan{
 const doc=book(s),sh=sheet(doc,source.sheetId),r=source.range;plainRange(sh,r,false);assert(r.columnCount===1&&r.rowCount<=10000,'invalid','Select one text column');
 if(mode.kind==='fixed')assert(mode.cuts.length>0&&mode.cuts.length<128&&mode.cuts.every((c,i)=>Number.isSafeInteger(c)&&c>0&&c<=32767&&(!i||c>mode.cuts[i-1]!)),'invalid','Fixed-width cut positions must be increasing positive integers');
 const rows:string[][]=[];let width=1,chars=0;
 for(let i=0;i<r.rowCount;i++){
  const v=readText(sh,r.row+i,r.column);assert((chars+=v.length)<=2000000,'limit','Split source text exceeds budget');const points=mode.kind==='fixed'?[...v]:[];
  const fields=mode.kind==='delimiter'?splitDelimited(v,mode.delimiter,mode.quoted):[...mode.cuts.map((cut,j)=>points.slice(j?mode.cuts[j-1]:0,cut).join('')),points.slice(mode.cuts.at(-1)).join('')];
  width=Math.max(width,fields.length);assert(width<=128&&width*r.rowCount<=MAX,'limit','Split output exceeds budget');rows.push(fields);
 }
 const output={row:dest.row,column:dest.column,rowCount:r.rowCount,columnCount:width},inPlace=dest.sheetId===source.sheetId&&dest.row===r.row&&dest.column===r.column;
 assert(dest.sheetId!==source.sheetId||inPlace||!overlap(r,output),'invalid','Split destination overlaps source');
 return writeMatrix(s,dest,rows.map(row=>Array.from({length:width},(_,i)=>string(row[i]??''))),overwrite,inPlace?r:undefined,width);
}
const scalarKey=(v:Scalar,matchCase:boolean):unknown=>v.kind==='blank'||v.kind==='string'&&!v.value?['blank']:v.kind==='string'?['string',matchCase?v.value:v.value.toUpperCase()]:[v.kind,v.value];
/** Compact only the selected rectangle; keep the first complete record and
 * do not delete entire worksheet rows or silently rebase unrelated cells. */
export function removeDuplicateRows(s:DocumentSnapshot,source:DataArea,keyColumns:readonly number[],header=true,matchCase=false):DataPlan{
 const sh=sheet(book(s),source.sheetId),r=source.range;plainRange(sh,r,true);
 assert(!sh.protection,'unsupported','Unprotect the worksheet before compacting rows');
 assert(r.rowCount>(header?1:0)&&keyColumns.length>0&&keyColumns.length<=r.columnCount&&new Set(keyColumns).size===keyColumns.length&&keyColumns.every(c=>Number.isInteger(c)&&c>=r.column&&c<r.column+r.columnCount),'invalid','Choose distinct key columns in the range');
 const start=r.row+Number(header),end=r.row+r.rowCount,seen=new Set<string>(),keep:number[]=[];
 for(let row=start;row<end;row++){
  // Reject formulas in all columns, not only key columns, rather than move
  // them without exact reference semantics.
  for(let c=r.column;c<r.column+r.columnCount;c++)literal(sh,row,c);
  const key=JSON.stringify(keyColumns.map(c=>scalarKey(literal(sh,row,c),matchCase)));
  if(!seen.has(key)){seen.add(key);keep.push(row);}
 }
 const edits:CellEdit[]=[];
 for(let row=start;row<end;row++)for(let c=r.column;c<r.column+r.columnCount;c++){
  const from=keep[row-start],prior=get(sh,row,c),next=from===undefined?undefined:get(sh,from,c);
  if(prior===next||JSON.stringify(prior)===JSON.stringify(next))continue;
  edits.push({row,column:c,cell:next?cloneData(next) as Cell:null});
 }
 const preview=keep.slice(0,12).map(row=>Array.from({length:Math.min(12,r.columnCount)},(_,i)=>text(literal(sh,row,r.column+i))));
 return resultPlan(s,sh,edits,preview,end-start-keep.length);
}
export type CleanMode='trim'|'clean'|'upper'|'lower'|'trimClean';
export function cleanDataText(s:DocumentSnapshot,source:DataArea,mode:CleanMode):DataPlan{
 const sh=sheet(book(s),source.sheetId),r=source.range;plainRange(sh,r,true);
 assert(['trim','clean','upper','lower','trimClean'].includes(mode),'invalid','Unknown cleaning method');
 const transform=(v:string)=>{let x=v;if(mode==='clean'||mode==='trimClean')x=x.replace(/[\x00-\x1f]/g,'');if(mode==='trim'||mode==='trimClean')x=x.replace(/^ +| +$/g,'').replace(/ +/g,' ');if(mode==='upper')x=x.toUpperCase();if(mode==='lower')x=x.toLowerCase();return x;};
 const edits:CellEdit[]=[],preview:string[][]=[];let chars=0;
 for(let row=r.row;row<r.row+r.rowCount;row++){
  const line:string[]=[];
  for(let col=r.column;col<r.column+r.columnCount;col++){
   const v=literal(sh,row,col);if(v.kind==='string')assert((chars+=v.value.length)<=2000000,'limit','Cleaning source text exceeds budget');const next=v.kind==='string'?string(transform(v.value)):v;
   if(JSON.stringify(v)!==JSON.stringify(next))edits.push({row,column:col,cell:withValue(get(sh,row,col),next)});
   if(line.length<12)line.push(text(next));
  }
  if(preview.length<12)preview.push(line);
 }
 return resultPlan(s,sh,edits,preview);
}
export type ConsolidateAggregate='sum'|'count'|'average'|'min'|'max';
export function consolidateData(s:DocumentSnapshot,sources:readonly DataArea[],dest:DataCell,aggregate:ConsolidateAggregate,headerRow=false,headerColumn=false,overwrite=false):DataPlan{
 const doc=book(s);assert(sources.length>=2&&sources.length<=8,'invalid','Choose two to eight source ranges');
 assert(['sum','count','average','min','max'].includes(aggregate),'invalid','Unknown consolidation aggregate');
 const shape=sources[0]!.range;
 assert(shape.rowCount>Number(headerRow)&&shape.columnCount>Number(headerColumn)&&shape.rowCount*shape.columnCount*sources.length<=MAX,'limit','Consolidation source exceeds budget');
 const output={row:dest.row,column:dest.column,rowCount:shape.rowCount,columnCount:shape.columnCount};
 const entries=sources.map(src=>{const sh=sheet(doc,src.sheetId);plainRange(sh,src.range,false);assert(src.range.rowCount===shape.rowCount&&src.range.columnCount===shape.columnCount,'invalid','Source ranges must have the same dimensions');assert(src.sheetId!==dest.sheetId||!overlap(src.range,output),'invalid','Consolidation destination overlaps source');return {sh,range:src.range};});
 const matrix:Scalar[][]=[];
 for(let i=0;i<shape.rowCount;i++){
  const row:Scalar[]=[];
  for(let j=0;j<shape.columnCount;j++){
   const vals=entries.map(e=>literal(e.sh,e.range.row+i,e.range.column+j));
   if(headerRow&&i===0||headerColumn&&j===0){assert(vals.every(v=>JSON.stringify(v)===JSON.stringify(vals[0])),'invalid','Consolidation headers must match');row.push(vals[0]!);continue;}
   assert(vals.every(v=>v.kind==='number'||v.kind==='blank'),'unsupported','Consolidation values must be numeric or blank');
   const nums=vals.filter((v):v is Extract<Scalar,{kind:'number'}>=>v.kind==='number').map(v=>v.value);
   const sum=nums.reduce((a,b)=>a+b,0);
   row.push(aggregate==='count'?number(nums.length):aggregate==='sum'?number(sum):!nums.length?blank:aggregate==='average'?number(sum/nums.length):number(aggregate==='min'?Math.min(...nums):Math.max(...nums)));
  }
  matrix.push(row);
 }
 return writeMatrix(s,dest,matrix,overwrite);
}
type Pattern=(r:readonly string[])=>string;
/** Bounded deterministic example inference. Require >=2 distinct examples,
 * and reject candidate rules that disagree on any unfilled row. */
export function flashFillData(s:DocumentSnapshot,source:DataArea,targetColumn:number):DataPlan{
 const sh=sheet(book(s),source.sheetId),r=source.range;plainRange(sh,r,false);
 assert(r.rowCount>=3&&r.rowCount<=2000&&r.columnCount>=1&&r.columnCount<=2&&(targetColumn<r.column||targetColumn>=r.column+r.columnCount),'invalid','Select one/two source columns and a separate example column');
 const target={row:r.row,column:targetColumn,rowCount:r.rowCount,columnCount:1};plainRange(sh,target,true);
 let chars=0;const inputs=Array.from({length:r.rowCount},(_,i)=>Array.from({length:r.columnCount},(_,j)=>{const v=literal(sh,r.row+i,r.column+j);assert(v.kind!=='error','unsupported','Example source contains an error');const value=text(v);assert(value.length<=1024&&(chars+=value.length)<=200000,'limit','Example text exceeds budget');return value;}));
 const examples=new Map<number,string>();
 for(let i=0;i<r.rowCount;i++){const v=literal(sh,r.row+i,targetColumn);if(v.kind==='blank')continue;assert(v.kind==='string'&&v.value.length<=1024,'invalid','Examples must be literal text');examples.set(i,v.value);}
 assert(examples.size>=2&&new Set(examples.values()).size>=2&&new Set([...examples.keys()].map(i=>JSON.stringify(inputs[i]))).size>=2&&examples.size<r.rowCount,'invalid','Provide at least two distinct examples and a blank target');
 const patterns:Pattern[]=[];
 const title=(v:string)=>v.toLowerCase().replace(/(^|\s)(\S)/gu,(_,a,b)=>a+b.toUpperCase());
 for(let c=0;c<r.columnCount;c++){
  const p:Pattern[]= [v=>v[c]!,v=>v[c]!.toUpperCase(),v=>v[c]!.toLowerCase(),v=>title(v[c]!),v=>v[c]!.trim()];
  for(const sep of [' ','-','_','@','.','/'])for(const part of [0,-1])p.push(v=>v[c]!.split(sep).at(part)??'');
  patterns.push(...p);
 }
 if(r.columnCount===2)for(const sep of ['', ' ', '-', '_', ', ', '.', '@'])for(const reverse of [false,true]){
  patterns.push(v=>v[reverse?1:0]!+sep+v[reverse?0:1]!,v=>(v[reverse?1:0]!+sep+v[reverse?0:1]!).toLowerCase(),v=>(v[reverse?1:0]!+sep+v[reverse?0:1]!).toUpperCase(),v=>v[reverse?1:0]!.slice(0,1)+sep+v[reverse?0:1]!);
 }
 const [first,example]=examples.entries().next().value!;
 const candidates:Pattern[]=[...patterns];
 for(const p of patterns){const base=p(inputs[first]!);if(!base)continue;const i=example.indexOf(base);if(i>=0&&example.indexOf(base,i+1)===-1){const pre=example.slice(0,i),post=example.slice(i+base.length);if(pre||post)candidates.push(v=>pre+p(v)+post);}}
 let chosen:string[]|undefined;
 for(const p of candidates){if(![...examples].every(([i,v])=>p(inputs[i]!)===v))continue;
  const output=inputs.map(p);if(chosen)assert(output.every((v,i)=>v===chosen![i]),'unsupported','Example pattern is ambiguous; provide more examples');else chosen=output;
 }
 assert(chosen,'unsupported','No supported example pattern matches');
 const edits:CellEdit[]=[];for(let i=0;i<chosen.length;i++)if(!examples.has(i)&&chosen[i]!=='')edits.push({row:r.row+i,column:targetColumn,cell:withValue(get(sh,r.row+i,targetColumn),string(chosen[i]!))});
 return resultPlan(s,sh,edits,chosen.slice(0,12).map(v=>[v]));
}
export interface ScenarioLimits {now?:()=>number;deadline?:number}
const coordKey=(a:DataCell)=>a.sheetId+'!'+a.row+':'+a.column;
function scenarioEngine(s:DocumentSnapshot,target:DataCell,variables:readonly DataCell[],limits:ScenarioLimits){
 const doc=book(s);assert(!hasHiddenFormulas(doc),'unsupported','Unprotect hidden formulas before running what-if calculations');
 const cells=doc.sheets.reduce((n,sh)=>n+Object.keys(sh.cells).length,0);
 assert(cells<=10000&&doc.sheets.length<=64,'limit','What-if workbook exceeds bounded calculation profile');
 assert(variables.length>=1&&variables.length<=2&&new Set([target,...variables].map(coordKey)).size===variables.length+1,'invalid','Formula and input cells must be distinct');
 assertCellAddress(target.row,target.column);const formula=get(sheet(doc,target.sheetId),target.row,target.column);assert(formula?.value.kind==='formula','invalid','Target must contain a formula');
 const old=variables.map(v=>{assertCellAddress(v.row,v.column);assert(!doc.sheets.some(sh=>sh.pivot?.sourceSheetId===v.sheetId&&inside(sh.pivot.source,v.row,v.column)),'unsupported','What-if changing cells cannot feed a materialized pivot source');const sh=sheet(doc,v.sheetId);plainRange(sh,{row:v.row,column:v.column,rowCount:1,columnCount:1},true);const c=get(sh,v.row,v.column);assert(c?.value.kind==='number','invalid','Changing cell must contain a literal number');return c.value.value;});
 let work=0,calls=0;
 const clock=limits.now,deadline=limits.deadline??(clock?clock()+1800:undefined);
 const evaluate=(values:readonly number[]):number=>{
  assert(++calls<=128&&work<2_000_000&&(!clock||deadline===undefined||clock()<=deadline),'limit','What-if calculation budget exceeded');
  assert(values.length===variables.length&&values.every(Number.isFinite),'invalid','Invalid scenario value');
  const candidate={...doc,sheets:doc.sheets.map(sh=>{
   const indices=variables.map((v,i)=>({v,i})).filter(e=>e.v.sheetId===sh.id);if(!indices.length)return sh;
   const cells={...sh.cells};for(const {v,i}of indices){const key=v.row+':'+v.column;cells[key]={...cells[key],value:number(values[i]!) };}
   return {...sh,cells};
  })};
  const calc=new WorkbookCalculator().calculate(candidate,{maxSteps:Math.min(500000,2_000_000-work),maxDepth:96,maxArrayCells:4096,...clock&&deadline!==undefined?{now:clock,deadline}:{}});
  work+=calc.steps;const result=calc.get(target.sheetId,target.row,target.column);
  assert(result.state==='valid'&&result.value?.kind==='number'&&!result.spill&&!result.array,'unsupported','What-if formula did not calculate a scalar number');return result.value.value;
 };
 return {doc,old,evaluate,calls:()=>calls};
}
export interface GoalSeekResult extends DataPlan {solution:number;value:number;iterations:number}
/** Bracketed root solve; no assumed monotonicity or fabricated success.
 * A discontinuity that never reaches the target fails the tolerance check. */
export function goalSeek(s:DocumentSnapshot,target:DataCell,input:DataCell,wanted:number,lower:number,upper:number,limits:ScenarioLimits={}):GoalSeekResult{
 assert([wanted,lower,upper].every(Number.isFinite)&&lower<upper,'invalid','Enter a finite target and increasing search bounds');
 const engine=scenarioEngine(s,target,[input],limits),tolerance=Math.max(1e-8,Math.abs(wanted)*1e-9);
 const residual=(x:number)=>{const v=engine.evaluate([x]);return {x,v,f:v-wanted};};
 let a=residual(lower),b=residual(upper),best=Math.abs(a.f)<=Math.abs(b.f)?a:b;
 if(Math.abs(best.f)>tolerance){assert(Math.sign(a.f)!==Math.sign(b.f),'unsupported','Search bounds do not bracket a solution');for(let i=0;i<64;i++){
  const mid=a.x/2+b.x/2;if(mid===a.x||mid===b.x)break;const c=residual(mid);
  if(Math.abs(c.f)<Math.abs(best.f))best=c;if(Math.abs(c.f)<=tolerance)break;
  if(Math.sign(c.f)===Math.sign(a.f))a=c;else b=c;
 }}
 assert(Math.abs(best.f)<=tolerance,'unsupported','Goal seek did not converge to the requested value');
 const sh=sheet(engine.doc,input.sheetId),edit={row:input.row,column:input.column,cell:withValue(get(sh,input.row,input.column),number(best.x))};
 return {...resultPlan(s,sh,[edit],[[String(best.x),String(best.v)]],engine.calls()),solution:best.x,value:best.v,iterations:engine.calls()};
}
/** One/two-variable static result table from actual isolated recalculation.
 * The source inputs remain unchanged. Does not emit Excel dataTable tokens. */
export function simulateData(s:DocumentSnapshot,target:DataCell,inputs:readonly {cell:DataCell;values:readonly number[]}[],dest:DataCell,overwrite=false,limits:ScenarioLimits={}):DataPlan{
 assert(inputs.length===1||inputs.length===2,'invalid','Choose one or two numeric inputs');
 assert(inputs.every(i=>i.values.length>0&&i.values.length<=64&&i.values.every(Number.isFinite)),'invalid','Invalid scenario values');
 const first=inputs[0]!,second=inputs[1];assert(first.values.length*(second?.values.length??1)<=64,'limit','Simulation supports at most 64 scenarios');
 const range={row:dest.row,column:dest.column,rowCount:second?second.values.length+1:first.values.length+1,columnCount:second?first.values.length+1:2};
 assert([target,...inputs.map(i=>i.cell)].every(c=>c.sheetId!==dest.sheetId||!inside(range,c.row,c.column)),'invalid','Simulation output overlaps formula or changing cell');
 const engine=scenarioEngine(s,target,inputs.map(i=>i.cell),limits);
 const matrix:Scalar[][]=second?[[blank,...first.values.map(number)],...second.values.map(y=>[number(y),...first.values.map(x=>number(engine.evaluate([x,y])))])]:[[string('Input'),string('Result')],...first.values.map(x=>[number(x),number(engine.evaluate([x]))])];
 return writeMatrix(s,dest,matrix,overwrite,undefined,engine.calls());
}
