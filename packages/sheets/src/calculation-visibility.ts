// SPDX-License-Identifier: MIT
import {assert} from '@office-ex/contracts';
import type {DeepReadonly,SheetAutoFilter,SheetPivot} from '@office-ex/core';
/** Only source row visibility/filter metadata, not transient UI geometry. */
export interface CalculationVisibility {
 readonly rows?:Readonly<Record<string,{readonly hidden?:boolean}>>;
 readonly autoFilter?:DeepReadonly<SheetAutoFilter>;
 readonly hiddenFormulas?:readonly string[];
 readonly pivot?:DeepReadonly<SheetPivot>;
 readonly protection?:object;
 readonly cells?:Readonly<Record<string,{readonly value:{readonly kind:string};readonly protection?:{readonly hidden?:boolean}}>>;
}
export function hiddenFormulaKeys(s:CalculationVisibility):readonly string[]{
 if(s.hiddenFormulas)return s.hiddenFormulas;
 if(!s.protection)return [];
 return Object.entries(s.cells??{}).filter(([,c])=>c.value.kind==='formula'&&c.protection?.hidden===true).map(([k])=>k).sort();
}
export function copyVisibility(s:CalculationVisibility):CalculationVisibility{
 const rows=Object.fromEntries(Object.entries(s.rows??{}).filter(([,v])=>v.hidden===true).map(([r])=>[r,{hidden:true}]));
 const f=s.autoFilter;
 const hiddenFormulas=hiddenFormulaKeys(s);
 const p=s.pivot;
 return {...p?{pivot:{...p,source:{...p.source},output:{...p.output},...(p.filterValue?{filterValue:{...p.filterValue}}:{})}}:{},...hiddenFormulas.length?{hiddenFormulas:[...hiddenFormulas]}:{},...Object.keys(rows).length?{rows}:{},...f?{autoFilter:{range:{...f.range},criteria:f.criteria.map(c=>({...c})),...(f.tableId===undefined?{}:{tableId:f.tableId})}}:{}};
}
export function sameVisibility(a:CalculationVisibility,b:CalculationVisibility|undefined):boolean{
 if(!b)return false;
 if(a.rows!==b.rows){
  const x=Object.keys(a.rows??{}).filter(k=>a.rows?.[k]?.hidden===true),y=Object.keys(b.rows??{}).filter(k=>b.rows?.[k]?.hidden===true);
  if(x.length!==y.length||x.some(k=>b.rows?.[k]?.hidden!==true))return false;
 }
 const x=hiddenFormulaKeys(a),y=hiddenFormulaKeys(b);
 return x.length===y.length&&x.every((k,i)=>k===y[i])&&(a.pivot===b.pivot||JSON.stringify(a.pivot??null)===JSON.stringify(b.pivot??null))&&(a.autoFilter===b.autoFilter||JSON.stringify(a.autoFilter??null)===JSON.stringify(b.autoFilter??null));
}
export function validateVisibility(s:CalculationVisibility):void{
 if(s.hiddenFormulas!==undefined){
  assert(Array.isArray(s.hiddenFormulas)&&s.hiddenFormulas.length<=1000000,'invalid','Invalid hidden formula metadata');
  let previous='';
  for(const key of s.hiddenFormulas){
   const m=/^([1-9]\d{0,6}):([1-9]\d{0,4})$/.exec(key);
   assert(m&&Number(m[1])<=1048576&&Number(m[2])<=16384&&key>previous,'invalid','Invalid hidden formula coordinate');
   previous=key;
  }
 }
 if(s.rows!==undefined){
  assert(typeof s.rows==='object'&&s.rows!==null&&!Array.isArray(s.rows)&&Object.keys(s.rows).length<=1048576,'invalid','Invalid calculation hidden rows');
  for(const [key,value]of Object.entries(s.rows))assert(/^[1-9]\d{0,6}$/.test(key)&&Number(key)<=1048576&&value&&value.hidden===true&&Object.keys(value).length===1,'invalid','Invalid calculation hidden row');
 }
 const p=s.pivot;
 if(p){
  const validRange=(r:DeepReadonly<SheetPivot['source']>,max:number)=>r&&[r.row,r.column,r.rowCount,r.columnCount].every(n=>Number.isSafeInteger(n)&&n>=1)&&r.row+r.rowCount-1<=1048576&&r.column+r.columnCount-1<=16384&&r.rowCount*r.columnCount<=max;
  assert(typeof p.name==='string'&&p.name.length>0&&p.name.length<=255&&typeof p.sourceSheetId==='string'&&p.sourceSheetId.length>0&&validRange(p.source,100000)&&validRange(p.output,4096),'invalid','Invalid calculation pivot metadata');
  const fields=[p.rowField,p.valueField,...p.columnField!==undefined?[p.columnField]:[],...p.filterField!==undefined?[p.filterField]:[]];
  assert(fields.every(f=>Number.isSafeInteger(f)&&f>=0&&f<p.source.columnCount)&&new Set(fields).size===fields.length&&['sum','count','average','min','max'].includes(p.aggregate),'invalid','Invalid calculation pivot fields');
  assert([p.caption,p.totalCaption,p.allCaption,p.blankCaption].every(v=>typeof v==='string'&&v.length<=255),'invalid','Invalid calculation pivot captions');
  const v=p.filterValue;
  if(v!==undefined)assert(p.filterField!==undefined&&v&&(
   v.kind==='blank'||v.kind==='number'&&Number.isFinite(v.value)||v.kind==='string'&&typeof v.value==='string'&&v.value.length<=255||v.kind==='boolean'&&typeof v.value==='boolean'),'invalid','Invalid calculation pivot filter item');
 }
 const f=s.autoFilter;if(!f)return;
 const r=f.range;
 assert(r&&[r.row,r.column,r.rowCount,r.columnCount].every(v=>Number.isSafeInteger(v)&&v>=1)&&r.rowCount>=2&&r.row+r.rowCount-1<=1048576&&r.column+r.columnCount-1<=16384&&r.rowCount*r.columnCount<=100000,'invalid','Invalid calculation filter range');
 assert(Array.isArray(f.criteria)&&f.criteria.length<=8,'invalid','Invalid calculation filter criteria');
 const seen=new Set<number>();
 for(const c of f.criteria){
  assert(c&&Number.isSafeInteger(c.column)&&c.column>=r.column&&c.column<r.column+r.columnCount&&!seen.has(c.column)&&['equal','contains','greater','less','blank','notBlank'].includes(c.operator)&&typeof c.value==='string'&&c.value.length<=32767,'invalid','Invalid calculation filter criterion');
  if(c.operator==='greater'||c.operator==='less')assert(/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(c.value.trim())&&Number.isFinite(Number(c.value)),'invalid','Invalid filter number');
  seen.add(c.column);
 }
}
