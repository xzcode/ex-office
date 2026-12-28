// SPDX-License-Identifier: MIT
/** Query the admitted, materialized native pivot output. Do not recompute
 * non-visible data or fabricate a cube query for unsupported layouts. */
import type {CellValue} from '@office-ex/core';
import type {CalculationWorkbook} from './calculation.js';
import type {M37Result} from './m37-evaluator.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Sheet=CalculationWorkbook['sheets'][number];
const error=(value:'#REF!'|'#VALUE!'):Scalar=>({kind:'error',value});
const unknown=():M37Result=>({kind:'unsupported'});
const blank:Scalar={kind:'blank'};
const text=(v:CellValue|undefined)=>v?.kind==='string'?v.value:undefined;
const sameText=(a:string,b:string)=>a.toUpperCase()===b.toUpperCase();
const sameItem=(v:CellValue|undefined,item:Scalar,blankCaption:string):boolean=>{
 if(v?.kind==='string'&&item.kind==='string')return sameText(v.value,item.value);
 if(v?.kind==='string'&&item.kind==='blank')return v.value===blankCaption;
 return v?.kind===item.kind&&'value'in v&&'value'in item&&v.value===item.value;
};
export function getPivotData(book:CalculationWorkbook,sheet:Sheet,anchor:{row1:number;row2:number;column1:number;column2:number},dataField:Scalar,pairs:readonly (readonly [Scalar,Scalar])[],tick:()=>void):M37Result{
 const p=sheet.pivot;
 if(!p||dataField.kind!=='string')return error('#REF!');
 const out=p.output;
 if(anchor.row2<out.row||anchor.row1>=out.row+out.rowCount||anchor.column2<out.column||anchor.column1>=out.column+out.columnCount)return error('#REF!');
 const source=book.sheets.find(s=>s.id===p.sourceSheetId);if(!source)return error('#REF!');
 const header=(field:number)=>text(source.cells[p.source.row+':'+(p.source.column+field)]?.value);
 const valueName=header(p.valueField);
 if(!valueName||!sameText(dataField.value,valueName)&&!sameText(dataField.value,p.caption))return error('#REF!');
 const page=p.filterField===undefined?0:2,head=out.row+page+(p.columnField===undefined?0:1);
 const lastRow=out.row+out.rowCount-1,lastCol=out.column+out.columnCount-1;
 if(head+1>=lastRow||out.column>=lastCol)return unknown();
 let row=lastRow,column=lastCol;const seen=new Set<number>();
 for(const [field,item]of pairs){
  tick();if(field.kind!=='string'||item.kind==='error')return error('#REF!');
  const f=[p.rowField,p.columnField,p.filterField].find(i=>i!==undefined&&header(i)!==undefined&&sameText(header(i)!,field.value));
  if(f===undefined||seen.has(f))return error('#REF!');seen.add(f);
  if(f===p.filterField){
   // A selected report-filter item is visible; an unselected page item
   // is not an independent displayed subtotal in this bounded layout.
   if(p.filterValue===undefined||!sameItem(p.filterValue,item,p.blankCaption))return error('#REF!');
  }else if(f===p.rowField){
   const hits:number[]=[];
   for(let r=head+1;r<lastRow;r++){tick();if(sameItem(sheet.cells[r+':'+out.column]?.value,item,p.blankCaption))hits.push(r);}
   if(hits.length!==1)return hits.length?unknown():error('#REF!');row=hits[0]!;
  }else{
   const hits:number[]=[];
   for(let c=out.column+1;c<lastCol;c++){tick();if(sameItem(sheet.cells[head+':'+c]?.value,item,p.blankCaption))hits.push(c);}
   if(hits.length!==1)return hits.length?unknown():error('#REF!');column=hits[0]!;
  }
 }
 const cell=sheet.cells[row+':'+column]?.value??blank;
 return cell.kind==='formula'||cell.kind==='blank'?unknown():cell;
}
