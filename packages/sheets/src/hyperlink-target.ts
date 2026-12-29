// SPDX-License-Identifier: MIT
import {safeExternalUrl} from '@office-ex/contracts';
import type {CalculationWorkbook} from './calculation.js';
import {parseFormula,type FormulaNode} from './formula.js';
import {resolveDefinedName} from './defined-names.js';
export type HyperlinkTarget={readonly kind:'cell';readonly sheetId:string;readonly row:number;readonly column:number}|{readonly kind:'web';readonly url:string};
/** Never interprets a link target as an executable formula. */
export function resolveHyperlink(book:CalculationWorkbook,current:string,location:string):HyperlinkTarget|undefined{
 if(!location||location.length>2048||/[\u0000-\u001f\u007f-\u009f\u202a-\u202e\u2066-\u2069]/u.test(location))return;
 if(!location.startsWith('#')){
  const url=safeExternalUrl(location);return url?{kind:'web',url}:undefined;
 }
 let ast:FormulaNode,scope=current;
 try{
  ast=parseFormula('='+location.slice(1));
  if(ast.kind==='name'){
   const d=resolveDefinedName(book,ast.name,current);if(!d)return;
   ast=parseFormula(d.source);scope=d.sheetId??current;
  }
 }catch{return;}
 if(ast.kind!=='reference'&&ast.kind!=='range')return;
 const first=ast.kind==='reference'?ast:ast.start,last=ast.kind==='reference'?ast:ast.end;
 const sheet=first.sheet?book.sheets.find(s=>s.name.toUpperCase()===first.sheet!.toUpperCase()):book.sheets.find(s=>s.id===scope);
 if(!sheet||last.sheet&&last.sheet.toUpperCase()!==sheet.name.toUpperCase())return;
 return {kind:'cell',sheetId:sheet.id,row:Math.min(first.row,last.row),column:Math.min(first.column,last.column)};
}
