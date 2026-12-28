// SPDX-License-Identifier: MIT
import {assert} from '@office-ex/contracts';
import type {DeepReadonly,SheetAutoFilter} from '@office-ex/core';
/** Only source row visibility/filter metadata, not transient UI geometry. */
export interface CalculationVisibility {
 readonly rows?:Readonly<Record<string,{readonly hidden?:boolean}>>;
 readonly autoFilter?:DeepReadonly<SheetAutoFilter>;
}
export function copyVisibility(s:CalculationVisibility):CalculationVisibility{
 const rows=Object.fromEntries(Object.entries(s.rows??{}).filter(([,v])=>v.hidden===true).map(([r])=>[r,{hidden:true}]));
 const f=s.autoFilter;
 return {...Object.keys(rows).length?{rows}:{},...f?{autoFilter:{range:{...f.range},criteria:f.criteria.map(c=>({...c})),...(f.tableId===undefined?{}:{tableId:f.tableId})}}:{}};
}
export function sameVisibility(a:CalculationVisibility,b:CalculationVisibility|undefined):boolean{
 if(!b)return false;
 if(a.rows!==b.rows){
  const x=Object.keys(a.rows??{}).filter(k=>a.rows?.[k]?.hidden===true),y=Object.keys(b.rows??{}).filter(k=>b.rows?.[k]?.hidden===true);
  if(x.length!==y.length||x.some(k=>b.rows?.[k]?.hidden!==true))return false;
 }
 return a.autoFilter===b.autoFilter||JSON.stringify(a.autoFilter??null)===JSON.stringify(b.autoFilter??null);
}
export function validateVisibility(s:CalculationVisibility):void{
 if(s.rows!==undefined){
  assert(typeof s.rows==='object'&&s.rows!==null&&!Array.isArray(s.rows)&&Object.keys(s.rows).length<=1048576,'invalid','Invalid calculation hidden rows');
  for(const [key,value]of Object.entries(s.rows))assert(/^[1-9]\d{0,6}$/.test(key)&&Number(key)<=1048576&&value&&value.hidden===true&&Object.keys(value).length===1,'invalid','Invalid calculation hidden row');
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
