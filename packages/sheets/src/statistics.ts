// SPDX-License-Identifier: MIT
import {StableMoments} from './numerical-stability.js';
import {assert} from '@office-ex/contracts';
import type {WorkbookSnapshot,CalculationCell} from './calculation.js';
import {calculationKey} from './calculation.js';
import type {CellRange} from './commands.js';

export interface SelectionStatistics {
  numericCount:number;nonempty:number;pending:number;errors:number;
  sum:number;mean?:number;minimum?:number;maximum?:number;sampleDeviation?:number;
}
/** Sparse analysis of visible selection values, never evaluates stale caches.
 * Does not scan implicit empty rows/columns of an entire worksheet. */
export function summarizeSelection(book:WorkbookSnapshot,sheetId:string,range:CellRange,calculated?:ReadonlyMap<string,CalculationCell>,excluded?:ReadonlySet<number>):SelectionStatistics{
 const sheet=book.sheets.find(s=>s.id===sheetId);assert(sheet,'invalid','Unknown worksheet');
 assert([range.row,range.column,range.rowCount,range.columnCount].every(n=>Number.isSafeInteger(n)&&n>=1)&&range.row+range.rowCount-1<=1048576&&range.column+range.columnCount-1<=16384,'invalid','Invalid statistics range');
 const result:SelectionStatistics={numericCount:0,nonempty:0,pending:0,errors:0,sum:0};const moments=new StableMoments();
 const visit=(row:number,col:number)=>{
  if(excluded?.has(row)||sheet.rows[row]?.hidden||sheet.columns[col]?.hidden)return;
  const cell=sheet.cells[row+':'+col],value=calculated?.get(calculationKey(sheetId,row,col));if(!cell&&!value?.spill)return;
  if((cell?.value.kind==='formula'||value?.spill)&&(!value||value.state==='unsupported'||value.state==='stale')){result.nonempty++;result.pending++;return;}
  const v=cell?.value.kind==='formula'||value?.spill?value?.value:cell?.value;
  if(!v||v.kind==='blank')return;
  result.nonempty++;
  if(v.kind==='error'){result.errors++;return;}
  if(v.kind!=='number')return;
  const n=v.value;result.numericCount++;moments.add(n);
  result.minimum=Math.min(result.minimum??Infinity,n);result.maximum=Math.max(result.maximum??-Infinity,n);
 };
 if(range.rowCount*range.columnCount<=10000){
  for(let r=range.row;r<range.row+range.rowCount;r++)for(let c=range.column;c<range.column+range.columnCount;c++)visit(r,c);
 }else {
  const keys=new Set(Object.keys(sheet.cells));for(const value of calculated?.values()??[])if(value.spill?.anchor.sheetId===sheetId)keys.add((value.spill.anchor.row+value.spill.rowOffset)+':'+(value.spill.anchor.column+value.spill.columnOffset));
  for(const key of keys){
  const [r,c]=key.split(':').map(Number);
  if(r!>=range.row&&r!<range.row+range.rowCount&&c!>=range.column&&c!<range.column+range.columnCount)visit(r!,c!);
 }}
 result.sum=moments.sum;
 if(result.numericCount)result.mean=moments.mean;
 if(result.numericCount>1)result.sampleDeviation=moments.deviation(result.numericCount-1);
 return result;
}
