// SPDX-License-Identifier: MIT
/** Formula auditing is a derived read-only projection. Never enumerate a
 * whole-axis reference or expand source data; bound parsing and result sizes. */
import {assert,assertCellAddress,OfficeError} from '@office-ex/contracts';
import {parseFormula,formulaIsSupported,walkFormula,type FormulaNode} from './formula.js';
import {definedNameKey,resolveDefinedName,visibleDefinedNames,freeFormulaNames} from './defined-names.js';
import {calculationKey,type CalculationWorkbook,type CalculationCell,type CalculationState} from './calculation.js';

export interface AuditCell {sheetId:string;row:number;column:number}
export interface AuditRange extends AuditCell {rowCount:number;columnCount:number}
export interface AuditReference extends AuditRange {name?:string;spill?:true}
export interface AuditTrace {references:readonly AuditReference[];incomplete:boolean;truncated:boolean}
export interface FormulaIssue extends AuditCell {source:string;state:Exclude<CalculationState,'valid'>;detail:string;reason?:CalculationCell['reason']}
type Calc=ReadonlyMap<string,CalculationCell>;
const limit=512;
const inside=(ref:AuditRange,c:AuditCell)=>ref.sheetId===c.sheetId&&c.row>=ref.row&&c.row<ref.row+ref.rowCount&&c.column>=ref.column&&c.column<ref.column+ref.columnCount;
function budget(max=200_000){let n=0;return ()=>{assert(++n<=max,'limit','Formula audit work budget exceeded');};}
function validate(book:CalculationWorkbook,cell:AuditCell){assertCellAddress(cell.row,cell.column);assert(book.sheets.some(s=>s.id===cell.sheetId),'invalid','Unknown audit sheet');}
/** Potential static references, including named definitions and spill extents
 * from the matching calculation revision. Lazy branch references are potential,
 * not necessarily evaluated. Unknown/dynamic source is explicitly incomplete. */
function collect(book:CalculationWorkbook,ast:FormulaNode,scope:string|undefined,calculation:Calc|undefined,tick:()=>void):AuditTrace{
 const references:AuditReference[]=[],keys=new Set<string>(),active=new Set<string>(),expanded=new Set<string>();
 const byName=new Map(book.sheets.map(s=>[s.name.toUpperCase(),s.id]));
 let incomplete=false,truncated=false;
 const add=(r:AuditReference)=>{
  const key=[r.sheetId,r.row,r.column,r.rowCount,r.columnCount,!!r.spill].join(':');
  if(keys.has(key))return;keys.add(key);
  if(references.length>=limit){truncated=true;return;}references.push(r);
 };
 const visit=(node:FormulaNode,current:string|undefined,name?:string)=>{
  tick();if(!formulaIsSupported(node,visibleDefinedNames(book,current)))incomplete=true;
  const resolve=(sheet:string|undefined)=>sheet===undefined?current:byName.get(sheet.toUpperCase());
  const spillAnchors=new Set<string>();
  // First record spill operands to avoid duplicate single-cell anchor entries.
  walkFormula(node,n=>{
   tick();if(n.kind==='spill'){
    const a=n.reference,sid=resolve(a.sheet);if(!sid){incomplete=true;return;}
    const key=calculationKey(sid,a.row,a.column),actual=calculation?.get(key);
    spillAnchors.add(key);
    if(!actual?.array)incomplete=true;
    add({sheetId:sid,row:a.row,column:a.column,rowCount:actual?.array?.rows??1,columnCount:actual?.array?.columns??1,spill:true,...name?{name}:{}});
   }
  });
  walkFormula(node,n=>{
   tick();if(n.kind!=='reference'&&n.kind!=='range')return;
   const a=n.kind==='range'?n.start:n,b=n.kind==='range'?n.end:n,sid=resolve(a.sheet),end=b.sheet===undefined?sid:resolve(b.sheet);
   if(!sid||end!==sid){incomplete=true;return;}
   if(n.kind==='reference'&&spillAnchors.has(calculationKey(sid,a.row,a.column)))return;
   add({sheetId:sid,row:Math.min(a.row,b.row),column:Math.min(a.column,b.column),rowCount:Math.abs(a.row-b.row)+1,columnCount:Math.abs(a.column-b.column)+1,...name?{name}:{}});
  });
  for(const free of freeFormulaNames(node)){
   tick();const d=resolveDefinedName(book,free,current);if(!d){incomplete=true;continue;}
   const key=definedNameKey(d);
   if(active.has(key)){incomplete=true;continue;}if(expanded.has(key))continue;
   if(active.size>=64){truncated=true;continue;}
   active.add(key);expanded.add(key);
   try{visit(parseFormula(d.source),d.sheetId,d.name);}catch(e){if(e instanceof OfficeError&&e.code==='limit')throw e;incomplete=true;}finally{active.delete(key);}
  }
 };
 try{visit(ast,scope);}catch(e){if(e instanceof OfficeError&&e.code==='limit')truncated=true;else throw e;}
 return {references,incomplete,truncated};
}
function read(book:CalculationWorkbook,cell:AuditCell,calculation?:Calc):AuditCell{
 const spill=calculation?.get(calculationKey(cell.sheetId,cell.row,cell.column))?.spill;
 return spill?spill.anchor:cell;
}
export function tracePrecedents(book:CalculationWorkbook,cell:AuditCell,calculation?:Calc):AuditTrace{
 validate(book,cell);const anchor=read(book,cell,calculation),v=book.sheets.find(s=>s.id===anchor.sheetId)?.cells[anchor.row+':'+anchor.column]?.value;
 if(v?.kind!=='formula')return {references:[],incomplete:false,truncated:false};
 try{return collect(book,parseFormula(v.source),anchor.sheetId,calculation,budget());}
 catch(e){if(e instanceof OfficeError)return {references:[],incomplete:true,truncated:e.code==='limit'};throw e;}
}
export function traceDependents(book:CalculationWorkbook,cell:AuditCell,calculation?:Calc):AuditTrace{
 validate(book,cell);
 const references:AuditReference[]=[],tick=budget();let incomplete=false,truncated=false;
 // A spill child can be referenced directly, while an A1# dependency
 // refers to the calculated rectangle at its anchor.
 try{for(const sheet of book.sheets)for(const [key,c] of Object.entries(sheet.cells)){
  tick();if(c.value.kind!=='formula')continue;
  const [row,column]=key.split(':').map(Number);
  let refs:AuditTrace;try{refs=collect(book,parseFormula(c.value.source),sheet.id,calculation,tick);}
  catch(e){if(e instanceof OfficeError){if(e.code==='limit'){truncated=true;break;}incomplete=true;continue;}throw e;}
  incomplete||=refs.incomplete;truncated||=refs.truncated;
  if(refs.references.some(r=>inside(r,cell))){
   if(references.length>=limit){truncated=true;return {references,incomplete,truncated};}
   references.push({sheetId:sheet.id,row:row!,column:column!,rowCount:1,columnCount:1});
  }
  if(refs.truncated){truncated=true;return {references,incomplete,truncated};}
 }}catch(e){if(e instanceof OfficeError&&e.code==='limit')truncated=true;else throw e;}
 return {references,incomplete,truncated};
}
export function findFormulaIssues(book:CalculationWorkbook,calculation:Calc|undefined):{issues:readonly FormulaIssue[];truncated:boolean}{
 const issues:FormulaIssue[]=[],tick=budget();let truncated=false;
 try{for(const sheet of book.sheets)for(const [key,c] of Object.entries(sheet.cells)){
  tick();if(c.value.kind!=='formula')continue;
  const [row,column]=key.split(':').map(Number),result=calculation?.get(calculationKey(sheet.id,row!,column!)),state=result?.state??'stale';
  if(state==='valid')continue;
  if(issues.length>=limit){truncated=true;return {issues,truncated};}
  issues.push({sheetId:sheet.id,row:row!,column:column!,source:c.value.source,state,detail:result?.value?.kind==='error'?result.value.value:'',...result?.reason?{reason:result.reason}:{}});
 }}catch(e){if(e instanceof OfficeError&&e.code==='limit')truncated=true;else throw e;}
 return {issues,truncated};
}
