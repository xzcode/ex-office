// SPDX-License-Identifier: MIT
import type {CellValue,DeepReadonly,SheetFilterCriterion} from '@office-ex/core';
/** Shared native/view filter comparison, independent of the calculator. */
export function matchesRowCriterion(v:DeepReadonly<CellValue>|undefined,criterion:Readonly<SheetFilterCriterion>):boolean{
 const {operator,value}=criterion;
 const text=!v||v.kind==='blank'?'':v.kind==='formula'?v.source:v.kind==='boolean'?v.value?'TRUE':'FALSE':String(v.value);
 if(operator==='blank')return text==='';
 if(operator==='notBlank')return text!=='';
 if(operator==='contains')return text.toLowerCase().includes(value.toLowerCase());
 if(operator==='equal')return text.toLowerCase()===value.toLowerCase();
 return v?.kind==='number'&&(operator==='greater'?v.value>Number(value):v.value<Number(value));
}
