// SPDX-License-Identifier: MIT
import {WorkbookCalculator,formatCellValue,type CalculationWorkbook,type CalculationCell,type CalculatedValue} from '@office-ex/sheets';
import type {FormulaArgumentPreviewRequest,FormulaArgumentPreview,FormulaArgumentValuePreview} from './formula-assistance-ui.js';
export interface FormulaPreviewTarget extends FormulaArgumentPreviewRequest {sheetId:string;row:number;column:number;locale:string;maxRows:number;maxColumns:number}
/** Evaluate the complete candidate at its real position in an isolated value
 * snapshot, so dependency cycles and spill obstructions appear before Apply.
 * Function/argument previews deliberately do not place their own spills. */
export function evaluateFormulaArgumentPreview(document:CalculationWorkbook,job:FormulaPreviewTarget,calculator=new WorkbookCalculator()):FormulaArgumentPreview{
 const target=document.sheets.find(s=>s.id===job.sheetId);if(!target)throw new Error('Unknown preview sheet');
 const key=job.row+':'+job.column,candidate={...document,sheets:document.sheets.map(s=>s===target?{...s,cells:{...s.cells,[key]:{value:{kind:'formula' as const,source:job.source}}}}:s)};
 const result=calculator.calculate(candidate,{maxSteps:2_000_000,maxDepth:128,maxRows:job.maxRows,maxColumns:job.maxColumns,now:()=>performance.now(),deadline:performance.now()+1500});
 const unavailable:FormulaArgumentValuePreview={state:'unsupported',text:''};
 const display=(v:CalculatedValue)=>formatCellValue(v,'General',{locale:job.locale,dateSystem:document.dateSystem??'1900'});
 const describe=(value:CalculationCell):FormulaArgumentValuePreview=>{
  if(value.array){const a=value.array,rows=Math.min(a.rows,3),columns=Math.min(a.columns,4),lines:string[]=[];for(let r=0;r<rows;r++){const values:string[]=[];for(let c=0;c<columns;c++)values.push(display(a.values[r*a.columns+c]!));if(a.columns>columns)values.push('…');lines.push(values.join(', '));}if(a.rows>rows)lines.push('…');return {state:value.state,text:'{'+lines.join('; ')+'}',valueType:'array',rows:a.rows,columns:a.columns};}
  return {state:value.state,text:value.value?display(value.value):'',...(value.value?{valueType:value.value.kind}:{})};
 };
 const preview=(source:string):FormulaArgumentValuePreview=>{
  if(!source.trim())return {state:'empty',text:''};
  try{return describe(result.evaluate(job.sheetId,source.startsWith('=')?source:'='+source,{row:job.row,column:job.column}));}catch{return unavailable;}
 };
 return {formula:job.source.trim()?describe(result.get(job.sheetId,job.row,job.column)):{state:'empty',text:''},function:preview(job.functionSource),arguments:job.arguments.map(preview)};
}
