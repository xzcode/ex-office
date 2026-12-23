// SPDX-License-Identifier: MIT
/** Range-level sorting and non-destructive row filtering. */
import {assert,assertCellAddress} from '@office-ex/contracts';
import {cloneData,patchCommand,type Cell,type CellValue,type DocumentSnapshot,type DocumentCommand,type DeepReadonly,type SheetAutoFilter,type SheetTable,type SheetFilterCriterion,type SheetFilterOperator} from '@office-ex/core';
import {assertCellRange,inside,overlap,contains,setCells,shiftFormula,type CellRange,type CellEdit} from './commands.js';
import {calculationKey,type CalculationCell,type CalculatedValue} from './calculation.js';

type Sheet=Extract<DocumentSnapshot['document'],{kind:'sheets'}>['sheets'][number];
function sheetOf(snapshot:DocumentSnapshot,sheetId:string):Sheet {
 assert(snapshot.document.kind==='sheets','invalid','Expected a workbook');
 const sheet=snapshot.document.sheets.find(s=>s.id===sheetId);
 assert(sheet,'invalid','Sheet does not exist');return sheet;
}
const blank=(cell:DeepReadonly<Cell>|undefined)=>!cell||cell.value.kind==='blank'||cell.value.kind==='string'&&cell.value.value==='';
const coordinate=(key:string):[number,number]=>{const [r,c]=key.split(':').map(Number);return [r!,c!];};
const MAX_AREA=100000;
/** The connected rectangle around a populated cell, bounded by empty
 * adjacent rows/columns. Styled-only cells do not extend a data region. */
export function currentDataRegion(snapshot:DocumentSnapshot,sheetId:string,row:number,column:number):CellRange {
 assertCellAddress(row,column);const sheet=sheetOf(snapshot,sheetId);
 let top=row,bottom=row,left=column,right=column;
 if(blank(sheet.cells[row+':'+column]))return {row,column,rowCount:1,columnCount:1};
 const rowIndex=new Map<number,number[]>(),colIndex=new Map<number,number[]>();
 for(const [key,cell] of Object.entries(sheet.cells)){
  if(blank(cell))continue;const [r,c]=coordinate(key);
  const rs=rowIndex.get(r)??[];rs.push(c);rowIndex.set(r,rs);
  const cs=colIndex.get(c)??[];cs.push(r);colIndex.set(c,cs);
 }
 for(const list of [...rowIndex.values(),...colIndex.values()])list.sort((a,b)=>a-b);
 const within=(list:readonly number[]|undefined,a:number,b:number)=>{if(!list)return false;let lo=0,hi=list.length;while(lo<hi){const mid=(lo+hi)>>>1;if(list[mid]!<a)lo=mid+1;else hi=mid;}return lo<list.length&&list[lo]!<=b;};
 for(;;){
  const before=top+':'+bottom+':'+left+':'+right;
  while(top>1&&within(rowIndex.get(top-1),left,right)){top--;assert((bottom-top+1)*(right-left+1)<=MAX_AREA,'limit','Data region exceeds operation budget');}
  while(bottom<1048576&&within(rowIndex.get(bottom+1),left,right)){bottom++;assert((bottom-top+1)*(right-left+1)<=MAX_AREA,'limit','Data region exceeds operation budget');}
  while(left>1&&within(colIndex.get(left-1),top,bottom)){left--;assert((bottom-top+1)*(right-left+1)<=MAX_AREA,'limit','Data region exceeds operation budget');}
  while(right<16384&&within(colIndex.get(right+1),top,bottom)){right++;assert((bottom-top+1)*(right-left+1)<=MAX_AREA,'limit','Data region exceeds operation budget');}
  if(before===top+':'+bottom+':'+left+':'+right)break;
 }
 return {row:top,column:left,rowCount:bottom-top+1,columnCount:right-left+1};
}
export interface SortKey {column:number;descending:boolean}
export interface SortOptions {range:CellRange;keys:readonly SortKey[];header:boolean;locale?:string;matchCase?:boolean;calculation?:ReadonlyMap<string,CalculationCell>}
function sortValue(sheet:Sheet,row:number,column:number,calculation:SortOptions['calculation']):CalculatedValue{
 const v=sheet.cells[row+':'+column]?.value??{kind:'blank'};
 if(v.kind!=='formula')return v;
 const result=calculation?.get(calculationKey(sheet.id,row,column));
 assert(result?.value&&(result.state==='valid'||result.state==='error'),'unsupported','Calculate formula sort keys first');
 return result.value;
}
function rank(v:CalculatedValue):number {return v.kind==='blank'||v.kind==='string'&&v.value===''?4:v.kind==='number'?0:v.kind==='string'?1:v.kind==='boolean'?2:3;}
function compare(a:CalculatedValue,b:CalculatedValue,collator:Intl.Collator,descending:boolean):number {
 const ar=rank(a),br=rank(b);
 if(ar===4||br===4)return ar-br; // Blanks stay last in both directions.
 let n=ar-br;
 if(!n){
  if(a.kind==='number'&&b.kind==='number')n=a.value<b.value?-1:a.value>b.value?1:0;
  else if(a.kind==='boolean'&&b.kind==='boolean')n=Number(a.value)-Number(b.value);
  else if(a.kind==='string'&&b.kind==='string')n=collator.compare(a.value,b.value);
  else if(a.kind==='error'&&b.kind==='error')n=collator.compare(a.value,b.value);
 }
 return descending?-n:n;
}
/** Reorder complete cells (value, formatting, rich runs), not individual
 * key columns. Move relative formula references with their cells; leave
 * absolute references and address-bound worksheet properties in place. */
export function sortDataRows(snapshot:DocumentSnapshot,sheetId:string,options:SortOptions):DocumentCommand{
 const sheet=sheetOf(snapshot,sheetId),range=options.range;
 assertCellRange(range,MAX_AREA);
 assert(options.keys.length>0&&options.keys.length<=8,'invalid','Choose one to eight sort keys');
 const seen=new Set<number>();
 for(const k of options.keys){assert(Number.isSafeInteger(k.column)&&k.column>=range.column&&k.column<range.column+range.columnCount&&!seen.has(k.column),'invalid','Invalid or duplicate sort column');seen.add(k.column);}
 const start=range.row+(options.header?1:0),end=range.row+range.rowCount;
 assert(end-start>=2,'invalid','Select at least two data rows');
 const dataRange={...range,row:start,rowCount:end-start};
 assert(!sheet.autoFilter?.criteria.length,'unsupported','Clear the active native filter before sorting');
 for(const table of sheet.tables??[])if(overlap(table.range,range))assert(options.header&&contains(range,table.range)&&contains(table.range,range),'unsupported','Sort the entire Excel table and retain its header');
 assert(!sheet.merges.some(m=>overlap(m,dataRange)),'unsupported','Unmerge the sort data first');
 for(const result of options.calculation?.values()??[])if(result.spill?.anchor.sheetId===sheetId){const a=result.spill.anchor;assert(!overlap({row:a.row,column:a.column,rowCount:result.spill.rows,columnCount:result.spill.columns},dataRange),'unsupported','Sort spilled results with SORT or SORTBY, or edit the array anchor');}
 assert(!Object.entries(sheet.rows).some(([r,d])=>d.hidden&&Number(r)>=start&&Number(r)<end),'unsupported','Unhide manually hidden rows before sorting');
 const collator=new Intl.Collator(options.locale??'en-US',{sensitivity:options.matchCase?'variant':'base',numeric:false});
 const rows=Array.from({length:end-start},(_,i)=>({row:start+i,keys:options.keys.map(k=>sortValue(sheet,start+i,k.column,options.calculation))}));
 rows.sort((a,b)=>{for(let i=0;i<options.keys.length;i++){const n=compare(a.keys[i]!,b.keys[i]!,collator,options.keys[i]!.descending);if(n)return n;}return a.row-b.row;});
 const edits:CellEdit[]=[];
 for(let i=0;i<rows.length;i++){
  const from=rows[i]!.row,to=start+i;
  if(from===to)continue;
  for(let c=range.column;c<range.column+range.columnCount;c++){
   const source=sheet.cells[from+':'+c],target=sheet.cells[to+':'+c];
   if(!source&&!target)continue;
   let cell:Cell|null=source?cloneData(source):null;
   if(cell?.value.kind==='formula')cell.value={kind:'formula',source:shiftFormula(cell.value.source,to-from,0,{document:snapshot.document as Extract<DocumentSnapshot['document'],{kind:'sheets'}>,sheetId})};
   edits.push({row:to,column:c,cell});
  }
 }
 return setCells(snapshot,sheetId,edits);
}

export type FilterOperator=SheetFilterOperator;
export type FilterCriterion=SheetFilterCriterion;
export interface DataFilter {range:CellRange;criteria:readonly FilterCriterion[]}
export interface FilterResult {hidden:Set<number>;matching:number;total:number}
function filterValue(value:DeepReadonly<CellValue>|undefined):string {
 if(!value||value.kind==='blank')return '';
 if(value.kind==='formula')return value.source;
 if(value.kind==='boolean')return value.value?'TRUE':'FALSE';
 return String(value.value);
}
/** Filtered rows are view-only state. Do not overwrite manual row hiding,
 * mutate cell data or make claims about Excel AutoFilter serialization. */
export function filterDataRows(snapshot:DocumentSnapshot,sheetId:string,filter:DataFilter):FilterResult {
 const sheet=sheetOf(snapshot,sheetId),range=filter.range;assertCellRange(range,MAX_AREA);
 assert(range.rowCount>=2&&filter.criteria.length<=8,'invalid','Choose data and filter criteria');
 const start=range.row+1,end=range.row+range.rowCount,seen=new Set<number>();
 assert(!sheet.merges.some(m=>m.row<end&&m.row+m.rowCount>start),'unsupported','Filtering through merged rows is not supported');
 const checks=filter.criteria.map(criterion=>{
  const {column,operator,value}=criterion;
  assert(Number.isSafeInteger(column)&&column>=range.column&&column<range.column+range.columnCount&&!seen.has(column),'invalid','Invalid or duplicate filter column');seen.add(column);
  assert(typeof value==='string'&&value.length<=32767&&['equal','contains','greater','less','blank','notBlank'].includes(operator),'invalid','Invalid filter criterion');
  if(operator==='greater'||operator==='less'){
   assert(/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value.trim())&&Number.isFinite(Number(value)),'invalid','Enter a valid numeric comparison');
  }
  const needle=value.toLowerCase();
  return (r:number)=>{
   const v=sheet.cells[r+':'+column]?.value,text=filterValue(v);
   if(operator==='blank')return text==='';
   if(operator==='notBlank')return text!=='';
   if(operator==='contains')return text.toLowerCase().includes(needle);
   if(operator==='equal')return text.toLowerCase()===needle;
   return v?.kind==='number'&&(operator==='greater'?v.value>Number(value):v.value<Number(value));
  };
 });
 const hidden=new Set<number>();let matching=0;
 for(let r=start;r<end;r++){if(checks.every(check=>check(r)))matching++;else hidden.add(r);}
 return {hidden,matching,total:end-start};
}

/** Native XLSX model operations. The view-only filter remains available for XLS. */
export function setNativeAutoFilter(snapshot:DocumentSnapshot,sheetId:string,range:CellRange,criteria:readonly FilterCriterion[]):DocumentCommand {
 const sheet=sheetOf(snapshot,sheetId);assertCellRange(range,MAX_AREA);
 const table=sheet.tables?.find(t=>contains(t.range,range)&&contains(range,t.range));
 assert(!sheet.tables?.some(t=>overlap(t.range,range)&&t!==table),'unsupported','Use the entire Excel table as the filter range');
 assert(!table||table.filterEnabled,'unsupported','This table has no native filter');
 const normalized=criteria.map(c=>({...c,operator:c.operator==='equal'&&c.value===''?'blank' as const:c.operator,value:c.operator==='blank'||c.operator==='notBlank'?'':c.value}));
 const filter:SheetAutoFilter={range:{...range},criteria:normalized,...(table?{tableId:table.id}:{})};
 filterDataRows(snapshot,sheetId,filter);
 const index=(snapshot.document as Extract<DocumentSnapshot['document'],{kind:'sheets'}>).sheets.findIndex(s=>s.id===sheetId);
 return patchCommand(snapshot,'SHT-02',[{op:'set',path:['sheets',index,'autoFilter'],value:filter}]);
}
export function clearNativeAutoFilter(snapshot:DocumentSnapshot,sheetId:string):DocumentCommand{
 const sheet=sheetOf(snapshot,sheetId),index=(snapshot.document as Extract<DocumentSnapshot['document'],{kind:'sheets'}>).sheets.findIndex(s=>s.id===sheetId);
 return patchCommand(snapshot,'SHT-02',sheet.autoFilter?[{op:'delete',path:['sheets',index,'autoFilter']}]:[]);
}
export function createDataTable(snapshot:DocumentSnapshot,sheetId:string,range:CellRange):DocumentCommand {
 const sheet=sheetOf(snapshot,sheetId);assertCellRange(range,MAX_AREA);
 assert(range.rowCount>=2&&!sheet.charts?.length,'unsupported','Select table headers and data on a sheet without drawings');
 assert(!sheet.merges.some(m=>overlap(m,range))&&!sheet.tables?.some(t=>overlap(t.range,range))&&!sheet.autoFilter,'unsupported','Clear intersecting filters/merges before creating a table');
 assert(snapshot.document.kind==='sheets','invalid','Expected workbook');
 const ids=new Set(snapshot.document.sheets.flatMap(s=>(s.tables??[]).map(t=>t.id))),names=new Set(snapshot.document.sheets.flatMap(s=>(s.tables??[]).map(t=>t.name.toLowerCase())));
 let id=1;while(ids.has(id)||names.has(('Table'+id).toLowerCase()))id++;
 const headers=new Set<string>(),columns:SheetTable['columns']=[];
 for(let c=range.column;c<range.column+range.columnCount;c++){
  const value=sheet.cells[range.row+':'+c]?.value;
  assert(value?.kind==='string'&&value.value.length>0&&value.value.length<=255&&!headers.has(value.value.toLowerCase()),'invalid','Use unique nonempty text headers for the table');
  headers.add(value.value.toLowerCase());columns.push({id:c-range.column+1,name:value.value});
 }
 const table:SheetTable={id,name:'Table'+id,range:{...range},columns,filterEnabled:true,style:{name:'TableStyleMedium2',firstColumn:false,lastColumn:false,rowStripes:true,columnStripes:false}};
 const index=snapshot.document.sheets.findIndex(s=>s.id===sheetId);
 return patchCommand(snapshot,'SHT-02',[{op:'set',path:['sheets',index,'tables'],value:[...sheet.tables??[],table]}]);
}
export function removeDataTable(snapshot:DocumentSnapshot,sheetId:string,tableId:number):DocumentCommand {
 const sheet=sheetOf(snapshot,sheetId);assert(snapshot.document.kind==='sheets','invalid','Expected workbook');
 const remaining=(sheet.tables??[]).filter(t=>t.id!==tableId);assert(remaining.length!==(sheet.tables??[]).length,'invalid','Table not found');
 const index=snapshot.document.sheets.findIndex(s=>s.id===sheetId),path=['sheets',index,'tables'];
 const operations:import('@office-ex/core').PatchOperation[]=remaining.length?[{op:'set',path,value:remaining}]:[{op:'delete',path}];
 if(sheet.autoFilter?.tableId===tableId)operations.push({op:'delete',path:['sheets',index,'autoFilter']});
 return patchCommand(snapshot,'SHT-02',operations);
}
