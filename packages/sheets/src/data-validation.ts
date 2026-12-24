// SPDX-License-Identifier: MIT
/** Read-only validation of a candidate edit, using the original calculation engine.
 * Rules are worksheet metadata, not a security boundary or a guarantee that all
 * imported or later recalculated cells are valid. */
import {assert,OfficeError} from '@office-ex/contracts';
import {patchCommand,previewModelPatch,validateSheetValidationRules,type SheetValidationRule,type SheetRange,type DeepReadonly,type DocumentSnapshot,type DocumentCommand,type CellValue} from '@office-ex/core';
import {parseFormula,formulaIsSupported,walkFormula,type FormulaNode} from './formula.js';
import {visibleDefinedNames} from './defined-names.js';
import {shiftFormula} from './commands.js';
import {WorkbookCalculator,type WorkbookSnapshot,type CalculationResult,type CalculatedValue,type CalculationCell} from './calculation.js';

export type ValidationRule=DeepReadonly<SheetValidationRule>;
const inside=(r:DeepReadonly<SheetRange>,row:number,column:number)=>row>=r.row&&row<r.row+r.rowCount&&column>=r.column&&column<r.column+r.columnCount;
export function validationAt(sheet:WorkbookSnapshot['sheets'][number],row:number,column:number):ValidationRule|undefined{
 return sheet.dataValidations?.find(r=>r.ranges.some(x=>inside(x,row,column)));
}
const numeric=(v:CalculatedValue|undefined)=>v?.kind==='number'?v.value:undefined;
const blank=(v:CellValue|CalculatedValue)=>v.kind==='blank'||v.kind==='string'&&!v.value.length;
const literal=(s:string):CalculatedValue|undefined=>{
 const a=parseFormula(s);
 if(['number','string','boolean','error'].includes(a.kind))return a as CalculatedValue;
 if(a.kind==='unary'&&(a.operator==='-'||a.operator==='+')&&a.operand.kind==='number')return{kind:'number',value:a.operator==='-'?-a.operand.value:a.operand.value};
 return undefined;
};
function inlineList(source:string):string[]|undefined{
 const a=parseFormula(source);if(a.kind!=='string')return;
 assert(a.value.length<=255&&a.value.length>0&&!/[\r\n]/.test(a.value),'unsupported','Inline validation list exceeds native profile');
 return a.value.split(',');
}
export function validateDataValidationProfile(document:WorkbookSnapshot):void{
 for(const sheet of document.sheets){
  validateSheetValidationRules(sheet.dataValidations);
  for(const rule of sheet.dataValidations??[]){
   for(const source of [rule.formula1,rule.formula2].filter((x):x is string=>x!==undefined)){
    const ast=parseFormula(source);
    assert(formulaIsSupported(ast,visibleDefinedNames(document,sheet.id)),'unsupported','Unsupported data validation formula');
    // Multi-area rules with relative references have ambiguous native anchors.
    if(rule.ranges.length>1)walkFormula(ast,n=>{
     if(n.kind==='reference')assert(n.rowAbsolute&&n.columnAbsolute,'unsupported','Relative multi-area validation outside profile');
     if(n.kind==='range')assert([n.start,n.end].every(r=>(n.axis==='columns'||r.rowAbsolute)&&(n.axis==='rows'||r.columnAbsolute)),'unsupported','Relative multi-area validation outside profile');
    });
    if(rule.type==='list'){
     if(ast.kind==='string'){inlineList(source);continue;}
     assert(ast.kind==='reference'||ast.kind==='range'||ast.kind==='name'||ast.kind==='error'&&ast.value==='#REF!','unsupported','List source must be an inline list or reference/name');
    }
   }
  }
 }
}
function workbook(snapshot:DocumentSnapshot):WorkbookSnapshot{assert(snapshot.document.kind==='sheets','invalid','Expected workbook');return snapshot.document;}
export function changeValidationRule(snapshot:DocumentSnapshot,sheetId:string,index:number|undefined,replacement:SheetValidationRule|undefined):DocumentCommand{
 const doc=workbook(snapshot),at=doc.sheets.findIndex(s=>s.id===sheetId);assert(at>=0,'invalid','Unknown worksheet');
 const sheet=doc.sheets[at]!,rules=[...(sheet.dataValidations??[])];
 assert(index===undefined?!!replacement:Number.isInteger(index)&&index>=0&&index<rules.length,'invalid','Unknown validation rule');
 if(index===undefined)rules.push(replacement!);else if(replacement)rules[index]=replacement;else rules.splice(index,1);
 const candidate={...doc,sheets:doc.sheets.map((s,i)=>i===at?{...s,dataValidations:rules.length?rules:undefined}:s)};
 validateDataValidationProfile(candidate);
 return patchCommand(snapshot,'SHT-02',[rules.length?{op:'set',path:['sheets',at,'dataValidations'],value:rules}:{op:'delete',path:['sheets',at,'dataValidations']}]);
}
function atSource(doc:WorkbookSnapshot,sheetId:string,rule:ValidationRule,source:string,row:number,column:number):string{
 const base=rule.ranges[0]!;
 return row===base.row&&column===base.column?source:shiftFormula(source,row-base.row,column-base.column,{document:doc,sheetId});
}
function compare(v:number,a:number,b:number|undefined,op:ValidationRule['operator']):boolean{
 switch(op){case 'equal':return v===a;case 'notEqual':return v!==a;case 'greaterThan':return v>a;case 'greaterThanOrEqual':return v>=a;case 'lessThan':return v<a;case 'lessThanOrEqual':return v<=a;case 'between':return b!==undefined&&a<=b&&v>=a&&v<=b;case 'notBetween':return b!==undefined&&a<=b&&(v<a||v>b);default:return false;}
}
function calculate(doc:WorkbookSnapshot,now?:()=>number,deadline?:number):CalculationResult{
 return new WorkbookCalculator().calculate(doc,{maxSteps:2_000_000,maxDepth:96,...(now&&deadline!==undefined?{now,deadline}:{})});
}
function scalarText(v:CalculatedValue):string{
 return v.kind==='blank'?'':v.kind==='boolean'?(v.value?'TRUE':'FALSE'):String(v.value);
}
function evaluated(doc:WorkbookSnapshot,sheetId:string,rule:ValidationRule,source:string,row:number,column:number,calc:()=>CalculationResult):CalculationCell{
 const shifted=atSource(doc,sheetId,rule,source,row,column),value=literal(shifted);
 return value?{state:value.kind==='error'?'error':'valid',value}:calc().evaluate(sheetId,shifted);
}
function listValues(doc:WorkbookSnapshot,sheetId:string,rule:ValidationRule,row:number,column:number,calc:()=>CalculationResult):readonly CalculatedValue[]{
 const values=inlineList(rule.formula1);if(values)return values.map(value=>({kind:'string',value}));
 const result=evaluated(doc,sheetId,rule,rule.formula1,row,column,calc);
 assert(result.state==='valid'&&result.value,'unsupported','List source cannot be evaluated');
 if(result.array){assert((result.array.rows===1||result.array.columns===1)&&result.array.values.length<=1024,'unsupported','List requires a bounded single row or column');return result.array.values.filter(v=>v.kind!=='error'&&!blank(v));}
 return result.value.kind==='error'||blank(result.value)?[]:[result.value];
}
export function validationListChoices(doc:WorkbookSnapshot,sheetId:string,row:number,column:number,now?:()=>number):readonly CalculatedValue[]{
 const sheet=doc.sheets.find(s=>s.id===sheetId);assert(sheet,'invalid','Unknown worksheet');
 const rule=validationAt(sheet,row,column);assert(rule?.type==='list','invalid','No list validation');
 let result:CalculationResult|undefined;const deadline=now?now()+1000:undefined;return listValues(doc,sheetId,rule,row,column,()=>result??=calculate(doc,now,deadline));
}
export interface ValidationIssue {sheetId:string;row:number;column:number;rule:ValidationRule;reason:'invalid'|'uncomputed'}
export function testValidationValue(doc:WorkbookSnapshot,sheetId:string,row:number,column:number,rule:ValidationRule,read:()=>CalculationResult):ValidationIssue|undefined{
 const bad=(reason:ValidationIssue['reason']='invalid'):ValidationIssue=>({sheetId,row,column,rule,reason});
 const sheet=doc.sheets.find(s=>s.id===sheetId)!;
 const source=sheet.cells[row+':'+column]?.value??{kind:'blank'};
 try{
  let value:CalculatedValue;
  if(source.kind==='formula'){
   const r=read().get(sheetId,row,column);
   if(r.state!=='valid'||!r.value||r.array&&r.array.values.length!==1)return bad('uncomputed');
   value=r.value;
  }else value=source;
  if(blank(value))return rule.allowBlank?undefined:bad();
  if(value.kind==='error')return bad();
  if(rule.type==='list'){
   const items=listValues(doc,sheetId,rule,row,column,read);
   return items.some(v=>scalarText(v).toUpperCase()===scalarText(value).toUpperCase())?undefined:bad();
  }
  const a=evaluated(doc,sheetId,rule,rule.formula1,row,column,read);
  if(a.state!=='valid'||!a.value||a.array&&a.array.values.length!==1)return bad('uncomputed');
  if(rule.type==='custom')return (a.value.kind==='boolean'&&a.value.value||a.value.kind==='number'&&a.value.value!==0)?undefined:bad();
  const lower=numeric(a.value);if(lower===undefined)return bad('uncomputed');
  let upper:number|undefined;
  if(rule.formula2){const b=evaluated(doc,sheetId,rule,rule.formula2,row,column,read);upper=numeric(b.value);if(b.state!=='valid'||upper===undefined||b.array&&b.array.values.length!==1)return bad('uncomputed');}
  const v=rule.type==='textLength'?scalarText(value).length:numeric(value);
  if(v===undefined||rule.type==='whole'&&!Number.isInteger(v)||rule.type==='date'&&(v<0||v>=(doc.dateSystem==='1904'?2957004:2958466))||rule.type==='time'&&(v<0||v>=1))return bad();
  return compare(v,lower,upper,rule.operator)?undefined:bad();
 }catch(e){if(e instanceof OfficeError)return bad('uncomputed');throw e;}
}
/** Project only commands touching worksheet cell values, then check changed
 * destinations against the same candidate workbook (including batch sources).
 * Existing invalid imported values, formatting-only edits and undo are not
 * retroactively rejected. Structural operations are guarded separately. */
export function validateCellEditCommand(snapshot:DocumentSnapshot,command:DocumentCommand,now?:()=>number):readonly ValidationIssue[]{
 if(snapshot.document.kind!=='sheets'||command.type!=='model.patch')return [];
 const doc=snapshot.document;
 if(!doc.sheets.some(s=>s.dataValidations?.length))return [];
 const touched=new Map<number,Set<string>|null>();
 for(const op of command.payload.operations){
  const p=op.path;if(p[0]!=='sheets'||typeof p[1]!=='number'||p[2]!=='cells'||!doc.sheets[p[1]]?.dataValidations?.length)continue;
  if(p.length===3){touched.set(p[1],null);continue;}
  if(typeof p[3]!=='string'||touched.get(p[1])===null)continue;
  const keys=touched.get(p[1])??new Set<string>();keys.add(p[3]);touched.set(p[1],keys);
 }
 if(!touched.size)return [];
 const next=previewModelPatch(snapshot,command).document;assert(next.kind==='sheets','invalid','Expected workbook');
 let result:CalculationResult|undefined,checked=0;const issues:ValidationIssue[]=[],deadline=now?now()+1500:undefined;
 for(const [i,keys]of touched){
  const prior=doc.sheets[i]!,sheet=next.sheets[i]!;
  const candidates=keys??new Set([...Object.keys(prior.cells),...Object.keys(sheet.cells)]);
  for(const key of candidates){
   const a=prior.cells[key]?.value??{kind:'blank'},b=sheet.cells[key]?.value??{kind:'blank'};
   if(JSON.stringify(a)===JSON.stringify(b))continue;
   const [row,column]=key.split(':').map(Number),rule=validationAt(sheet,row!,column!);
   if(!rule||!rule.showErrorMessage)continue;
   assert(++checked<=4096,'limit','Validation edit batch exceeds limit');
   if(now&&deadline!==undefined&&now()>deadline){issues.push({sheetId:sheet.id,row:row!,column:column!,rule,reason:'uncomputed'});return issues;}
   const issue=testValidationValue(next,sheet.id,row!,column!,rule,()=>result??=calculate(next,now,deadline));
   if(issue){issues.push(issue);if(issue.reason==='uncomputed'||rule.errorStyle==='stop')return issues;}
  }
 }
 return issues;
}
