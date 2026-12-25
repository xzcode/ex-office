/** Recovered atomic spreadsheet transactions; source model is never mutated. */
import { assert, assertCellAddress, assertId } from '@office-ex/contracts';
import { patchCommand, isHiddenFormula, cloneData, assertPlainData, validateCell, previewModelPatch, type Cell, type CellStyle, type CellDiagonalBorder, type SheetConditionalRule, type ConditionalRuleInput, type SheetValidationRule, type SheetChart, type SheetChartOptions, type SheetDefinedName, type Sheet, type SheetView, type SheetsDocument, type DocumentSnapshot, type DocumentCommand, type PatchOperation } from '@office-ex/core';
import { parseFormula, serializeFormula, columnName, formulaIsSupported, walkFormula, type FormulaNode, type FormulaReference, type FormulaRange } from './formula.js';
import { cellFromInput, formatCell, type CellInputOptions } from './formatting.js';
import type { WorkbookSnapshot, CalculationResult, CalculationCell } from './calculation.js';
import {visibleDefinedNames,validateDefinedNameProfile,assertNameScopePreserved,type DefinedNameBook} from './defined-names.js';
import {validateConditionalProfile} from './conditional-formatting.js';
export interface CellRange { row:number;column:number;rowCount:number;columnCount:number }
export interface CellEdit { row:number;column:number;cell:Cell|null }
type SheetSnapshot = WorkbookSnapshot['sheets'][number];
type Axis = 'rows'|'columns';
interface Dimension {height?:number;width?:number;hidden?:boolean}
export function cellKey(row:number, column:number):string {
  assertCellAddress(row, column);
  return `${row}:${column}`;
}
export function assertCellRange(range:CellRange, maxCells = Number.MAX_SAFE_INTEGER):void {
  assertCellAddress(range.row, range.column);
  assert(Number.isSafeInteger(range.rowCount) && range.rowCount > 0 && Number.isSafeInteger(range.columnCount) && range.columnCount > 0, "invalid", "Invalid cell range");
  assertCellAddress(range.row + range.rowCount - 1, range.column + range.columnCount - 1);
  assert(range.rowCount * range.columnCount <= maxCells, "limit", "Selected cell operation exceeds budget");
}
export const inside = (range:CellRange, row:number, column:number) => row >= range.row && row < range.row + range.rowCount && column >= range.column && column < range.column + range.columnCount;
export const overlap = (a:CellRange, b:CellRange) => a.row < b.row + b.rowCount && b.row < a.row + a.rowCount && a.column < b.column + b.columnCount && b.column < a.column + a.columnCount;
export const contains = (a:CellRange, b:CellRange) => inside(a, b.row, b.column) && inside(a, b.row + b.rowCount - 1, b.column + b.columnCount - 1);
function book(snapshot:DocumentSnapshot):WorkbookSnapshot {
  assert(snapshot.document.kind === "sheets", "invalid", "Expected sheets document");
  return snapshot.document;
}
function sheetIndex(snapshot:DocumentSnapshot, id:string):number {
  const index = book(snapshot).sheets.findIndex((s) => s.id === id);
  assert(index >= 0, "invalid", "Sheet does not exist");
  return index;
}
function edit(snapshot:DocumentSnapshot, operations:PatchOperation[]):DocumentCommand {
  return patchCommand(snapshot, "SHT-02", operations);
}
/** Keep small/medium edits granular, even when their selection is part
 * of a very large sheet. Large operations retain the bounded whole-map
 * fallback; the session coalesces consecutive cell patches into one copy. */
function cellMapOperations(snapshot:DocumentSnapshot,index:number,cells:Record<string,Cell>):PatchOperation[]{
  const prior=book(snapshot).sheets[index]!.cells,operations:PatchOperation[]=[],limit=4096;
  const full=():PatchOperation[]=>[{op:'set',path:['sheets',index,'cells'],value:cells}];
  for(const key of Object.keys(prior)){
    if(!Object.hasOwn(cells,key))operations.push({op:'delete',path:['sheets',index,'cells',key]});
    if(operations.length>limit)return full();
  }
  for(const [key,cell]of Object.entries(cells)){
    if(prior[key]!==cell)operations.push({op:'set',path:['sheets',index,'cells',key],value:cell});
    if(operations.length>limit)return full();
  }
  return operations;
}
function cellsCommand(snapshot:DocumentSnapshot, index:number, cells:Record<string,Cell>):DocumentCommand {
  return edit(snapshot,cellMapOperations(snapshot,index,cells));
}
function assertEditableCoordinate(sheet:SheetSnapshot, row:number, column:number):void {
  const merged = sheet.merges.find((m) => inside(m, row, column));
  assert(!merged || row === merged.row && column === merged.column, "unsupported", "Edit the merged cell anchor");
}
export function setCells(snapshot:DocumentSnapshot, sheetId:string, edits:readonly CellEdit[]):DocumentCommand {
  assert(edits.length <= 1e5, "limit", "Cell edit budget exceeded");
  const index = sheetIndex(snapshot, sheetId), sheet = book(snapshot).sheets[index], keys = /* @__PURE__ */ new Set();
  const tableUpdates=sheet.tables?cloneData(sheet.tables) as Sheet['tables']:undefined;let headerChanged=false;
  if(tableUpdates)for(const e of edits)for(const table of tableUpdates){
    const r=table.range;if(e.row!==r.row||e.column<r.column||e.column>=r.column+r.columnCount)continue;
    assert(e.cell?.value.kind==='string'&&e.cell.value.value.length>0&&e.cell.value.value.length<=255,'invalid','Table header must be nonempty text');
    const col=table.columns[e.column-r.column]!;if(col.name!==e.cell.value.value){col.name=e.cell.value.value;headerChanged=true;}
  }
  const finish=(operations:PatchOperation[])=>edit(snapshot,headerChanged?[...operations,{op:'set',path:['sheets',index,'tables'],value:tableUpdates!}]:operations);
  if (edits.length <= 4096) return finish(edits.map((e) => {
    const key = cellKey(e.row, e.column);
    assert(!keys.has(key), "invalid", "Duplicate cell in edit batch");
    keys.add(key);
    assertEditableCoordinate(sheet, e.row, e.column);
    return e.cell === null ? { op: "delete", path: ["sheets", index, "cells", key] } : { op: "set", path: ["sheets", index, "cells", key], value: e.cell };
  }));
  const cells = { ...sheet.cells };
  for (const e of edits) {
    const key = cellKey(e.row, e.column);
    assert(!keys.has(key), "invalid", "Duplicate cell in edit batch");
    keys.add(key);
    assertEditableCoordinate(sheet, e.row, e.column);
    if (e.cell === null) delete cells[key];
    else cells[key] = e.cell;
  }
  return finish(cellMapOperations(snapshot,index,cells));
}
function checkedAst(source:string,names?:ReadonlySet<string>):FormulaNode {
  const ast = parseFormula(source);
  assert(formulaIsSupported(ast,names), "unsupported", "Unknown formulas prevent structural edits");
  return ast;
}
function transform(ast:FormulaNode, ref:(r:FormulaReference)=>FormulaNode, range?:(r:FormulaRange)=>FormulaNode):FormulaNode {
  if (ast.kind === "reference") return ref(ast);
  if (ast.kind === "range") {
    if (range) return range(ast);
    const a = ref(ast.start), b = ref(ast.end);
    return a.kind !== "reference" || b.kind !== "reference" ? { kind: "error", value: "#REF!" } : { ...ast, start: a, end: b };
  }
  if (ast.kind === "binary") return { ...ast, left: transform(ast.left, ref, range), right: transform(ast.right, ref, range) };
  if (ast.kind === "unary") return { ...ast, operand: transform(ast.operand, ref, range) };
  if (ast.kind === "call") return { ...ast, args: ast.args.map((a) => transform(a, ref, range)) };
  if (ast.kind === "spill") {const next=ref(ast.reference);return next.kind==='reference'?{...ast,reference:next}:next;}
  if (ast.kind === "invoke") return {...ast,callee:transform(ast.callee,ref,range),args:ast.args.map(a=>transform(a,ref,range))};
  if (ast.kind === "array") return {...ast,rows:ast.rows.map(row=>row.map(value=>transform(value,ref,range)))};
  return ast;
}
function rewriteValidationRules(document:WorkbookSnapshot,sheet:SheetSnapshot,apply:(ast:FormulaNode)=>FormulaNode):SheetValidationRule[]|undefined{
 return sheet.dataValidations?.map(rule=>{
  const rewriteSource=(source:string)=>{
   const ast=checkedAst(source,visibleDefinedNames(document,sheet.id)),next=apply(ast);
   return JSON.stringify(ast)===JSON.stringify(next)?source:serializeFormula(next);
  };
  return {...cloneData(rule),formula1:rewriteSource(rule.formula1),...(rule.formula2?{formula2:rewriteSource(rule.formula2)}:{})} as SheetValidationRule;
 });
}
function rewriteConditionalRules(document:WorkbookSnapshot,sheet:SheetSnapshot,apply:(ast:FormulaNode)=>FormulaNode):SheetConditionalRule[]|undefined{
 return sheet.conditionalRules?.map(rule=>{
  const copy=cloneData(rule) as SheetConditionalRule;
  if(copy.type==='expression'){
   const ast=checkedAst(copy.formula,visibleDefinedNames(document,sheet.id)),next=apply(ast);
   if(JSON.stringify(ast)!==JSON.stringify(next))copy.formula=serializeFormula(next);
  }
  return copy;
 });
}
function rewrite(document:WorkbookSnapshot,apply:(ast:FormulaNode,sheet:SheetSnapshot)=>FormulaNode,sheets:readonly SheetSnapshot[]=document.sheets):Sheet[] {
  return sheets.map((sheet) => {
    const cells:Record<string,Cell> = {};
    for (const [key, cell] of Object.entries(sheet.cells)) {
      if (cell.value.kind === "formula") {
        const ast = checkedAst(cell.value.source,visibleDefinedNames(document,sheet.id)), after = apply(ast, sheet);
        const same = JSON.stringify(ast) === JSON.stringify(after);
        cells[key] = { ...cloneData(cell), value: { kind: "formula", source: same ? cell.value.source : serializeFormula(after) } };
      } else cells[key] = cloneData(cell);
    }
    const validations=rewriteValidationRules(document,sheet,ast=>apply(ast,sheet));
    const conditions=rewriteConditionalRules(document,sheet,ast=>apply(ast,sheet));
    return { ...cloneData(sheet), cells,...(validations?{dataValidations:validations}:{}),...(conditions?{conditionalRules:conditions}:{}) } as Sheet;
  });
}
/** Transform each definition in its own scope, with no implicit caller sheet.
 * Existing profile guarantees explicit absolute references. */
function rewriteNames(document:WorkbookSnapshot,apply:(ast:FormulaNode,scopeId:string)=>FormulaNode):SheetDefinedName[]|undefined{
 if(!document.definedNames)return undefined;
 validateDefinedNameProfile(document);
 return document.definedNames.map(d=>{
  const ast=checkedAst(d.source,visibleDefinedNames(document,d.sheetId)),next=apply(ast,d.sheetId??'');
  return {...d,source:JSON.stringify(ast)===JSON.stringify(next)?d.source:serializeFormula(next)};
 });
}
function setSheets(snapshot:DocumentSnapshot, sheets:Sheet[], definitions?:SheetDefinedName[]):DocumentCommand {
  const document=book(snapshot),ops:PatchOperation[]=[{op:'set',path:['sheets'],value:sheets}];
  const names=definitions??document.definedNames;
  validateDefinedNameProfile({...document,sheets,definedNames:names});
  if(definitions!==undefined&&JSON.stringify(document.definedNames??[])!==JSON.stringify(definitions))
    ops.push(definitions.length?{op:'set',path:['definedNames'],value:definitions}:{op:'delete',path:['definedNames']});
  return edit(snapshot,ops);
}
export function renameSheet(snapshot:DocumentSnapshot, sheetId:string, name:string):DocumentCommand {
  const document=book(snapshot),index=sheetIndex(snapshot,sheetId),old=document.sheets[index].name.toLowerCase();
  const apply=(ast:FormulaNode)=>transform(ast,r=>r.sheet?.toLowerCase()===old?{...r,sheet:name}:r);
  const sheets=rewrite(document,apply);sheets[index].name=name;
  return setSheets(snapshot,sheets,rewriteNames(document,apply));
}
export function addSheet(snapshot:DocumentSnapshot, name:string, id?:string, index?:number):DocumentCommand {
  const document2 = book(snapshot);
  const sheets = rewrite(document2,(ast)=>ast);
  let next = 1;
  while (sheets.some((s) => s.id === `sheet-${next}`)) next++;
  const identifier = id ?? `sheet-${next}`, target = index ?? sheets.length;
  assert(Number.isInteger(target) && target >= 0 && target <= sheets.length, "invalid", "Invalid sheet insertion index");
  assert(!sheets.some((s) => s.id === identifier), "invalid", "Duplicate sheet ID");
  sheets.splice(target, 0, { id: identifier, name, cells: {}, rows: {}, columns: {}, merges: [] });
  return setSheets(snapshot, sheets);
}
/** Duplicate the represented worksheet graph in one undoable edit. Local
 * references stay local; explicit self references are retargeted to the copy.
 * Workbook-wide table IDs/names are allocated instead of duplicated. */
export function duplicateSheet(snapshot:DocumentSnapshot,sheetId:string,name:string,id:string):DocumentCommand{
  assert(!book(snapshot).sheets.some(s=>s.pivot&&(s.id===sheetId||s.pivot.sourceSheetId===sheetId)),'unsupported','Remove dependent pivot tables before changing source/output worksheet structure');
 const d=book(snapshot),index=sheetIndex(snapshot,sheetId),source=d.sheets[index]!;
 assertId(id);assert(d.sheets.length<128&&!d.sheets.some(s=>s.id===id||s.name.toLowerCase()===name.toLowerCase()),'invalid','Duplicate worksheet identity or sheet count limit');
 const copy=cloneData(source) as Sheet;copy.id=id;copy.name=name;
 for(const [key,c]of Object.entries(copy.cells))if(c.value.kind==='formula'){
  const ast=checkedAst(c.value.source,visibleDefinedNames(d,source.id)),next=transform(ast,r=>r.sheet?.toLowerCase()===source.name.toLowerCase()?{...r,sheet:name}:r);
  if(JSON.stringify(ast)!==JSON.stringify(next))copy.cells[key]={...c,value:{kind:'formula',source:serializeFormula(next)}};
 }
 const validations=rewriteValidationRules(d,source,ast=>transform(ast,r=>r.sheet?.toLowerCase()===source.name.toLowerCase()?{...r,sheet:name}:r));if(validations)copy.dataValidations=validations;
 const conditions=rewriteConditionalRules(d,source,ast=>transform(ast,r=>r.sheet?.toLowerCase()===source.name.toLowerCase()?{...r,sheet:name}:r));if(conditions)copy.conditionalRules=conditions;
 const tables=d.sheets.flatMap(s=>s.tables??[]),ids=new Set(tables.map(t=>t.id)),names=new Set(tables.map(t=>t.name.toLowerCase())),remap=new Map<number,number>();let nextId=1;
 for(const table of copy.tables??[]){
  while(ids.has(nextId))nextId++;assert(nextId<=2147483647,'limit','Table ID exhausted');
  const original=table.id;table.id=nextId;ids.add(nextId);remap.set(original,nextId);
  const prefix=table.name.slice(0,230);let n=1,newName=prefix+'_Copy';
  while(names.has(newName.toLowerCase()))newName=prefix+'_Copy'+(++n);
  names.add(newName.toLowerCase());table.name=newName;
 }
 if(copy.autoFilter?.tableId!==undefined){const tableId=remap.get(copy.autoFilter.tableId);assert(tableId!==undefined,'invalid','Missing copied table');copy.autoFilter.tableId=tableId;}
 const definitions=d.definedNames?.map(n=>({...n}))??[];
 for(const def of d.definedNames??[])if(def.sheetId===source.id){
  const ast=checkedAst(def.source,visibleDefinedNames(d,source.id)),next=transform(ast,r=>r.sheet?.toLowerCase()===source.name.toLowerCase()?{...r,sheet:name}:r);
  definitions.push({...def,sheetId:id,source:JSON.stringify(ast)===JSON.stringify(next)?def.source:serializeFormula(next)});
 }
 const sheets=[...d.sheets.slice(0,index+1),copy,...d.sheets.slice(index+1)] as Sheet[];
 validateDefinedNameProfile({...d,sheets,definedNames:definitions});
 const operations:PatchOperation[]=[{op:'splice',path:['sheets'],index:index+1,deleteCount:0,items:[copy]}];
 if(definitions.length!==(d.definedNames?.length??0))operations.push({op:'set',path:['definedNames'],value:definitions});
 return edit(snapshot,operations);
}
export function deleteSheet(snapshot:DocumentSnapshot, sheetId:string):DocumentCommand {
  assert(!book(snapshot).sheets.some(s=>s.pivot&&(s.id===sheetId||s.pivot.sourceSheetId===sheetId)),'unsupported','Remove dependent pivot tables before changing source/output worksheet structure');
  const document2 = book(snapshot), index = sheetIndex(snapshot, sheetId);
  assert(document2.sheets.length > 1, "invalid", "A workbook must retain one sheet");
  const old = document2.sheets[index].name.toLowerCase();
  const apply=(ast:FormulaNode)=>transform(ast,r=>r.sheet?.toLowerCase()===old?{kind:'error',value:'#REF!'}:r);
  const sheets=rewrite(document2,apply,document2.sheets.filter(s=>s.id!==sheetId));
  return setSheets(snapshot,sheets,rewriteNames(document2,apply)?.filter(d=>d.sheetId!==sheetId));
}
export function moveSheet(snapshot:DocumentSnapshot, sheetId:string, index:number):DocumentCommand {
  const previous = sheetIndex(snapshot, sheetId), sheets = rewrite(book(snapshot),(ast)=>ast);
  assert(Number.isInteger(index) && index >= 0 && index < sheets.length, "invalid", "Invalid sheet order");
  const [sheet] = sheets.splice(previous, 1);
  sheets.splice(index, 0, sheet);
  return setSheets(snapshot, sheets);
}
function shiftInterval(first:number, last:number, start:number, count:number, removing:boolean):[number,number]|undefined {
  if (!removing) return [first >= start ? first + count : first, last >= start ? last + count : last];
  const end = start + count - 1;
  if (last < start) return [first, last];
  if (first > end) return [first - count, last - count];
  if (first >= start && last <= end) return void 0;
  const a = first < start ? first : start, b = last > end ? last - count : start - 1;
  return a <= b ? [a, b] : void 0;
}
function dimensions2(snapshot:DocumentSnapshot, sheetId:string, axis:Axis, start:number, count:number, removing:boolean):DocumentCommand {
  assert(!book(snapshot).sheets.some(s=>s.pivot&&(s.id===sheetId||s.pivot.sourceSheetId===sheetId)),'unsupported','Remove dependent pivot tables before changing source/output worksheet structure');
  const index = sheetIndex(snapshot, sheetId), target = book(snapshot).sheets[index], dimension = axis === "rows" ? "row" : "column", size = axis === "rows" ? "rowCount" : "columnCount", maximum = axis === "rows" ? 1048576 : 16384;
  assert(!target.tables?.length&&!target.autoFilter,'unsupported','Clear native filters and convert tables to ranges before changing worksheet structure');
  assert(!target.print?.area&&!target.print?.repeatRows&&!target.print?.repeatColumns&&!target.print?.rowBreaks&&!target.print?.columnBreaks,'unsupported','Clear print ranges, titles and manual breaks before changing worksheet structure');
  assert(Number.isSafeInteger(start) && start >= 1 && Number.isSafeInteger(count) && count >= 1 && start + count - 1 <= maximum, "invalid", "Invalid row or column operation");
  const refers = (ref:FormulaReference, scopeId:string) => ref.sheet === void 0 ? scopeId === sheetId : ref.sheet.toLowerCase() === target.name.toLowerCase();
  // A relative validation expression is anchored to the first target. Moving
  // an arbitrary slice of its input/target rectangle may need rule splitting;
  // do not invent a uniform relocation for that unverified case.
  for(const sh of book(snapshot).sheets)for(const rule of sh.dataValidations??[])for(const source of [rule.formula1,rule.formula2]){
    if(!source)continue;
    walkFormula(parseFormula(source),n=>{
      if(n.kind==='reference'&&refers(n,sh.id))assert(dimension==='row'?n.rowAbsolute:n.columnAbsolute,'unsupported','Relative data validation requires explicit rebasing before structural edits');
      if(n.kind==='range'&&refers(n.start,sh.id)&&!(n.axis==='columns'&&axis==='rows'||n.axis==='rows'&&axis==='columns'))
        assert([n.start,n.end].every(r=>dimension==='row'?r.rowAbsolute:r.columnAbsolute),'unsupported','Relative data validation requires explicit rebasing before structural edits');
    });
  }
  for(const sh of book(snapshot).sheets)for(const rule of sh.conditionalRules??[])if(rule.type==='expression')walkFormula(parseFormula(rule.formula),n=>{
    if(n.kind==='reference'&&refers(n,sh.id))assert(dimension==='row'?n.rowAbsolute:n.columnAbsolute,'unsupported','Relative conditional formula requires explicit rebasing before structural edits');
    if(n.kind==='range'&&refers(n.start,sh.id)&&!(n.axis==='columns'&&axis==='rows'||n.axis==='rows'&&axis==='columns'))assert([n.start,n.end].every(r=>dimension==='row'?r.rowAbsolute:r.columnAbsolute),'unsupported','Relative conditional formula requires explicit rebasing before structural edits');
  });
  const apply=(ast:FormulaNode,scopeId:string)=>transform(ast, (r) => {
    if (!refers(r, scopeId)) return r;
    const value = r[dimension];
    if (removing && value >= start && value < start + count) return { kind: "error", value: "#REF!" };
    const next = value >= start ? value + (removing ? -count : count) : value;
    return next > maximum ? { kind: "error", value: "#REF!" } : { ...r, [dimension]: next };
  }, (r) => {
    if (!refers(r.start, scopeId) || r.axis === "columns" && axis === "rows" || r.axis === "rows" && axis === "columns") return r;
    const backwards = r.start[dimension] > r.end[dimension], bounds = shiftInterval(Math.min(r.start[dimension], r.end[dimension]), Math.max(r.start[dimension], r.end[dimension]), start, count, removing);
    if (!bounds || bounds[1] > maximum) return { kind: "error", value: "#REF!" };
    return { ...r, start: { ...r.start, [dimension]: bounds[backwards ? 1 : 0] }, end: { ...r.end, [dimension]: bounds[backwards ? 0 : 1] } };
  });
  const document=book(snapshot),sheets=rewrite(document,(ast,sh)=>apply(ast,sh.id));
  const definitions=rewriteNames(document,apply);
  const sheet = sheets[index], cells:Record<string,Cell> = {};
  // All chart ranges are local, bounded single-column vectors. Rebase
  // anchors and source references atomically. Reject an edit that would
  // destroy a source vector, rather than silently remove a chart or series.
  if(sheet.charts){
    const shift=(range:CellRange):CellRange=>{
      const bounds=shiftInterval(range[dimension],range[dimension]+range[size]-1,start,count,removing);
      assert(bounds&&bounds[1]<=maximum,'unsupported','Operation would delete or overflow a chart data range');
      return {...range,[dimension]:bounds[0],[size]:bounds[1]-bounds[0]+1};
    };
    const position=(at:number,anchor=false)=>{
      if(removing&&at>=start&&at<start+count){assert(anchor,'unsupported','Operation would delete a chart series label');return Math.min(start,maximum);}
      const result=at>=start?at+(removing?-count:count):at;
      assert(result<=maximum,'unsupported','Operation would overflow a chart reference');return result;
    };
    sheet.charts=sheet.charts.map(chart=>{
      const categories=shift(chart.categories),series=chart.series.map(s=>({...s,values:shift(s.values),...(s.label?{label:{...s.label,[dimension]:position(s.label[dimension])}}:{})}));
      assert(categories.columnCount===1&&series.every(s=>s.values.columnCount===1&&s.values.rowCount===categories.rowCount),'unsupported','Operation would misalign chart data vectors');
      return {...chart,categories,series,anchor:{...chart.anchor,[dimension]:position(chart.anchor[dimension],true)}};
    });
  }
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const [row, column] = key.split(":").map(Number), value = axis === "rows" ? row : column;
    if (removing && value >= start && value < start + count) continue;
    const next = value >= start ? value + (removing ? -count : count) : value;
    assert(next <= maximum, "unsupported", "Insertion would discard cells at the sheet boundary");
    cells[cellKey(axis === "rows" ? next : row, axis === "columns" ? next : column)] = cell;
  }
  sheet.cells = cells;
  const metadata:Record<string,Dimension> = {};
  for (const [key, value] of Object.entries(sheet[axis])) {
    const at = Number(key);
    if (removing && at >= start && at < start + count) continue;
    const next = at >= start ? at + (removing ? -count : count) : at;
    assert(next <= maximum, "unsupported", "Insertion would discard dimension metadata");
    metadata[String(next)] = value;
  }
  sheet[axis] = metadata;
  sheet.merges = sheet.merges.flatMap((merge) => {
    const bounds = shiftInterval(merge[dimension], merge[dimension] + merge[size] - 1, start, count, removing);
    if (!bounds) return [];
    assert(bounds[1] <= maximum, "unsupported", "Insertion would discard a merged range");
    return [{ ...merge, [dimension]: bounds[0], [size]: bounds[1] - bounds[0] + 1 }];
  }).filter((m) => m.rowCount * m.columnCount > 1);
  if(sheet.conditionalRules){
    sheet.conditionalRules=sheet.conditionalRules.flatMap(rule=>{
      const ranges=rule.ranges.flatMap(r=>{
        const bounds=shiftInterval(r[dimension],r[dimension]+r[size]-1,start,count,removing);
        if(!bounds)return [];
        assert(bounds[1]<=maximum,'unsupported','Insertion would discard conditional range');
        return [{...r,[dimension]:bounds[0],[size]:bounds[1]-bounds[0]+1}];
      });
      return ranges.length?[{...rule,ranges}]:[];
    });
    if(!sheet.conditionalRules.length)delete sheet.conditionalRules;
  }
  if(sheet.dataValidations){
    sheet.dataValidations=sheet.dataValidations.flatMap(rule=>{
      const ranges=rule.ranges.flatMap(r=>{
        const bounds=shiftInterval(r[dimension],r[dimension]+r[size]-1,start,count,removing);
        if(!bounds)return [];
        assert(bounds[1]<=maximum,'unsupported','Insertion would discard validation range');
        return [{...r,[dimension]:bounds[0],[size]:bounds[1]-bounds[0]+1}];
      });
      return ranges.length?[{...rule,ranges}]:[];
    });
    if(!sheet.dataValidations.length)delete sheet.dataValidations;
  }
  if (sheet.view) {
    const field = axis === "rows" ? "frozenRows" : "frozenColumns", value = sheet.view[field];
    if (value !== void 0 && start <= value) sheet.view[field] = removing ? Math.max(start - 1, value - count) : Math.min(maximum - 1, value + count);
  }
  return setSheets(snapshot,sheets,definitions);
}
export function insertRows(snapshot:DocumentSnapshot, sheetId:string, start:number, count = 1):DocumentCommand {
  return dimensions2(snapshot, sheetId, "rows", start, count, false);
}
export function deleteRows(snapshot:DocumentSnapshot, sheetId:string, start:number, count = 1):DocumentCommand {
  return dimensions2(snapshot, sheetId, "rows", start, count, true);
}
export function insertColumns(snapshot:DocumentSnapshot, sheetId:string, start:number, count = 1):DocumentCommand {
  return dimensions2(snapshot, sheetId, "columns", start, count, false);
}
export function deleteColumns(snapshot:DocumentSnapshot, sheetId:string, start:number, count = 1):DocumentCommand {
  return dimensions2(snapshot, sheetId, "columns", start, count, true);
}
export function mergeCells(snapshot:DocumentSnapshot, sheetId:string, range:CellRange):DocumentCommand {
  assertCellRange(range);
  assert(range.rowCount * range.columnCount > 1, "invalid", "A merge needs at least two cells");
  const index = sheetIndex(snapshot, sheetId), sheet = book(snapshot).sheets[index];
  assert(!sheet.merges.some((m) => overlap(m, range)), "unsupported", "Merged ranges overlap");
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const [row, column] = key.split(":").map(Number);
    if (inside(range, row, column) && (row !== range.row || column !== range.column)) assert(cell.value.kind === "blank", "unsupported", "Merge would discard a value");
  }
  return edit(snapshot, [{ op: "set", path: ["sheets", index, "merges"], value: [...sheet.merges, range] }]);
}
export function unmergeCells(snapshot:DocumentSnapshot, sheetId:string, range:CellRange):DocumentCommand {
  assertCellRange(range);
  const index = sheetIndex(snapshot, sheetId), sheet = book(snapshot).sheets[index];
  assert(sheet.merges.every((m) => !overlap(m, range) || contains(range, m)), "unsupported", "Select the complete merged range");
  return edit(snapshot, [{ op: "set", path: ["sheets", index, "merges"], value: sheet.merges.filter((m) => !overlap(m, range)) }]);
}
export function shiftFormula(source:string, rowDelta:number, columnDelta:number, context?:{document:DefinedNameBook;sheetId:string;targetSheetId?:string}):string {
  const ast = checkedAst(source,context?visibleDefinedNames(context.document,context.sheetId):undefined);
  if(context?.targetSheetId)assertNameScopePreserved(context.document,ast,context.sheetId,context.targetSheetId);
  const shifted = transform(ast, (r) => {
    const row = r.row + (r.rowAbsolute ? 0 : rowDelta), column = r.column + (r.columnAbsolute ? 0 : columnDelta);
    return row < 1 || row > 1048576 || column < 1 || column > 16384 ? { kind: "error", value: "#REF!" } : { ...r, row, column };
  }, (range) => {
    const shift = (r:FormulaReference):FormulaReference => ({ ...r, row: r.row + (r.rowAbsolute || range.axis === "columns" ? 0 : rowDelta), column: r.column + (r.columnAbsolute || range.axis === "rows" ? 0 : columnDelta) });
    const a = shift(range.start), b = shift(range.end);
    if ([a, b].some((r) => r.row < 1 || r.row > 1048576 || r.column < 1 || r.column > 16384)) return { kind: "error", value: "#REF!" };
    return { ...range, start: a, end: b };
  });
  return serializeFormula(shifted);
}
export function copyCells(snapshot:DocumentSnapshot, sourceSheetId:string, range:CellRange, targetSheetId:string, row:number, column:number):DocumentCommand {
  assertCellRange(range, 1e5);
  assertCellRange({ row, column, rowCount: range.rowCount, columnCount: range.columnCount });
  const source = book(snapshot).sheets[sheetIndex(snapshot, sourceSheetId)], targetIndex = sheetIndex(snapshot, targetSheetId), target = book(snapshot).sheets[targetIndex], destination = { ...range, row, column };
  assert(source.merges.every((m) => !overlap(m, range) || contains(range, m)), "unsupported", "Select entire merged cells to copy");
  assert(target.merges.every((m) => !overlap(m, destination) || contains(destination, m)), "unsupported", "Paste intersects part of a merged cell");
  const cells = { ...target.cells };
  for (const key of Object.keys(cells)) {
    const [r, c] = key.split(":").map(Number);
    if (inside(destination, r, c)) delete cells[key];
  }
  for (const [key, cell] of Object.entries(source.cells)) {
    const [r, c] = key.split(":").map(Number);
    if (!inside(range, r, c)) continue;
    cells[cellKey(r + row - range.row, c + column - range.column)] = cell.value.kind === "formula" ? { ...cell, value: { kind: "formula", source: shiftFormula(cell.value.source, row - range.row, column - range.column,{document:book(snapshot),sheetId:sourceSheetId,targetSheetId}) } } : cell;
  }
  const merges = [...target.merges.filter((m) => !overlap(m, destination)), ...source.merges.filter((m) => contains(range, m)).map((m) => ({ ...m, row: m.row + row - range.row, column: m.column + column - range.column }))];
  return edit(snapshot, [...cellMapOperations(snapshot,targetIndex,cells), { op: "set", path: ["sheets", targetIndex, "merges"], value: merges }]);
}
/** Suggest SUM for contiguous numeric/formula cells above, then left of
 * an empty destination. The caller previews the formula before committing.
 * Stop at blank/text boundaries; reject merges and hidden data instead of
 * silently totaling a different selection. */
export function suggestAutoSum(snapshot:DocumentSnapshot,sheetId:string,row:number,column:number):{source:string;range:CellRange}{
 assertCellAddress(row,column);const sheet=book(snapshot).sheets[sheetIndex(snapshot,sheetId)]!;
 assert(!sheet.autoFilter?.criteria.length,'unsupported','Clear active filters before AutoSum');
 const target=sheet.cells[cellKey(row,column)];
 assert(!target||target.value.kind==='blank','invalid','AutoSum requires an empty target cell');
 assert(!sheet.merges.some(m=>inside(m,row,column))&&!sheet.rows[String(row)]?.hidden&&!sheet.columns[String(column)]?.hidden,'unsupported','AutoSum target must be visible and unmerged');
 const scan=(vertical:boolean):CellRange|undefined=>{
  let r=row-(vertical?1:0),c=column-(vertical?0:1),count=0;
  while(r>=1&&c>=1){
   const value=sheet.cells[cellKey(r,c)]?.value;if(!value||value.kind!=='number'&&value.kind!=='formula')break;
   assert(!sheet.rows[String(r)]?.hidden&&!sheet.columns[String(c)]?.hidden,'unsupported','AutoSum would include hidden cells');
   if(value.kind==='formula')checkedAst(value.source);
   assert(++count<=100000,'limit','AutoSum range exceeds budget');
   r-=vertical?1:0;c-=vertical?0:1;
  }
  return count?{row:vertical?row-count:row,column:vertical?column:column-count,rowCount:vertical?count:1,columnCount:vertical?1:count}:undefined;
 };
 const range=scan(true)??scan(false);assert(range,'invalid','No adjacent numeric cells to sum');
 assert(!sheet.merges.some(m=>overlap(m,range)),'unsupported','AutoSum requires an unmerged range');
 const address=(r:number,c:number)=>columnName(c)+r;
 return {source:'=SUM('+address(range.row,range.column)+':'+address(range.row+range.rowCount-1,range.column+range.columnCount-1)+')',range};
}
export type PasteSpecialMode='values'|'formats';
/** Paste only typed values or represented cell format properties. This is an
 * explicit same-workbook range operation, not a re-parse of displayed TSV.
 * Formulas must have a verified current result for values-only paste. */
export function pasteCellsSpecial(snapshot:DocumentSnapshot,sourceSheetId:string,range:CellRange,targetSheetId:string,row:number,column:number,mode:PasteSpecialMode,calculation?:{revision:number;get(sheetId:string,row:number,column:number):CalculationCell}):DocumentCommand{
 assert(mode==='values'||mode==='formats','invalid','Invalid paste special mode');assertCellRange(range,100000);
 const destination={...range,row,column};assertCellRange(destination,100000);
 const source=book(snapshot).sheets[sheetIndex(snapshot,sourceSheetId)]!,target=book(snapshot).sheets[sheetIndex(snapshot,targetSheetId)]!;
 assert(!source.merges.some(m=>overlap(m,range))&&!target.merges.some(m=>overlap(m,destination)),'unsupported','Paste special requires unmerged cells');
 const edits:CellEdit[]=[];
 for(let r=0;r<range.rowCount;r++)for(let c=0;c<range.columnCount;c++){
  const sr=range.row+r,sc=range.column+c,tr=row+r,tc=column+c,from=source.cells[cellKey(sr,sc)],to=target.cells[cellKey(tr,tc)];
  let next:Cell;
  if(mode==='values'){
   let value=from?.value??{kind:'blank' as const};
   if(value.kind==='formula'||calculation?.get(sourceSheetId,sr,sc).spill){
    assert(calculation?.revision===snapshot.revision,'conflict','Recalculate copied formulas before pasting values');
    const result=calculation.get(sourceSheetId,sr,sc);assert((result.state==='valid'||result.state==='error')&&result.value,'unsupported','Copied formula has no current result');value=result.value;
   }
   const {richText,...rest}=to??{value:{kind:'blank' as const}};next={...cloneData(rest),value:cloneData(value)};
  }else{
   const {style,styleId,numberFormat,namedStyle,...rest}=to??{value:{kind:'blank' as const}};
   next={...cloneData(rest),...(from?.style?{style:cloneData(from.style)}:{}),...(from?.styleId?{styleId:from.styleId}:{}),...(from?.numberFormat!==undefined?{numberFormat:from.numberFormat}:{}),...(from?.namedStyle?{namedStyle:from.namedStyle}:{})};
  }
  edits.push({row:tr,column:tc,cell:next.value.kind==='blank'&&Object.keys(next).length===1?null:next});
 }
 return setCells(snapshot,targetSheetId,edits);
}
/** Explicit numeric series. Existing target formatting stays in place.
 * Reject multiple seed columns/rows, merged ranges and non-finite values. */
export function fillNumericSeries(snapshot:DocumentSnapshot,sheetId:string,range:CellRange,step:number):DocumentCommand{
 assertCellRange(range,100000);assert((range.rowCount===1)!==(range.columnCount===1),'invalid','Select one row or column with at least two cells');
 assert(Number.isFinite(step)&&step!==0,'invalid','Series step must be a finite nonzero number');
 const sheet=book(snapshot).sheets[sheetIndex(snapshot,sheetId)]!;
 assert(!sheet.merges.some(m=>overlap(m,range)),'unsupported','Unmerge the fill range first');
 const first=sheet.cells[cellKey(range.row,range.column)]?.value;assert(first?.kind==='number','invalid','Series must start with a numeric cell');
 const count=Math.max(range.rowCount,range.columnCount),edits:CellEdit[]=[];
 for(let i=1;i<count;i++){
  const row=range.row+(range.columnCount===1?i:0),column=range.column+(range.rowCount===1?i:0),value=first.value+step*i;
  assert(Number.isFinite(value),'invalid','Numeric series overflow');
  const {richText,...rest}=sheet.cells[cellKey(row,column)]??{value:{kind:'blank' as const}};
  edits.push({row,column,cell:{...cloneData(rest),value:{kind:'number',value}}});
 }
 return setCells(snapshot,sheetId,edits);
}
export function clearCells(snapshot:DocumentSnapshot, sheetId:string, range:CellRange):DocumentCommand {
  assertCellRange(range);
  const index = sheetIndex(snapshot, sheetId), cells = { ...book(snapshot).sheets[index].cells };
  for (const [key, cell] of Object.entries(cells)) {
    const [row, column] = key.split(":").map(Number);
    if (!inside(range, row, column)) continue;
    const {richText,...rest}=cell;
    if (Object.keys(rest).length === 1) delete cells[key];
    else cells[key] = { ...rest, value: { kind: "blank" } };
  }
  return cellsCommand(snapshot, index, cells);
}
export function formatCells(snapshot:DocumentSnapshot, sheetId:string, range:CellRange, format:{style?:CellStyle;numberFormat?:string}):DocumentCommand {
  assertCellRange(range, 1e5);
  const index = sheetIndex(snapshot, sheetId), sheet = book(snapshot).sheets[index], cells = { ...sheet.cells };
  const font=Object.fromEntries(Object.entries(format.style??{}).filter(([key])=>['fontFamily','fontSize','bold','italic','underline','color'].includes(key))),hasFont=Object.keys(font).length>0;
  for (let r = range.row; r < range.row + range.rowCount; r++) for (let c = range.column; c < range.column + range.columnCount; c++) {
    const key = cellKey(r, c), before = cells[key] ?? { value: { kind: "blank" } };
    const style=format.style!==undefined?{...before.style,...format.style}:undefined;
    if(style&&format.style?.border!==undefined)delete style.borderEdges;
    if(style&&format.style?.borderEdges!==undefined)delete style.border;
    const richText=before.richText&&hasFont?before.richText.map(r=>({...r,style:{...r.style,...font}})):before.richText;
    cells[key] = { ...before, ...(style?{style}:{}), ...(richText?{richText}:{}), ...format.numberFormat !== void 0 ? { numberFormat: format.numberFormat } : {} };
  }
  return cellsCommand(snapshot, index, cells);
}
/** Change only the diagonal stroke. A merged cell is one visible anchor;
 * hidden subordinate cells retain their pre-existing source formatting. */
export function setCellDiagonalBorder(snapshot:DocumentSnapshot,sheetId:string,range:CellRange,border:CellDiagonalBorder|null):DocumentCommand{
  assertCellRange(range,100000);
  if(border!==null){assertPlainData(border);validateCell({value:{kind:'blank'},style:{diagonalBorder:border}});}
  const index=sheetIndex(snapshot,sheetId),sheet=book(snapshot).sheets[index]!,cells={...sheet.cells};
  const covered=new Set<string>();
  for(const merge of sheet.merges){
    if(!overlap(merge,range))continue;
    assert(contains(range,merge),'unsupported','Select the complete merged cell before changing its diagonal border');
    for(let r=merge.row;r<merge.row+merge.rowCount;r++)for(let c=merge.column;c<merge.column+merge.columnCount;c++)if(r!==merge.row||c!==merge.column)covered.add(cellKey(r,c));
  }
  for(let r=range.row;r<range.row+range.rowCount;r++)for(let c=range.column;c<range.column+range.columnCount;c++){
    const key=cellKey(r,c);if(covered.has(key))continue;
    const prior=cells[key];
    if(border===null&&!prior?.style?.diagonalBorder)continue;
    if(border!==null&&prior?.style?.diagonalBorder&&JSON.stringify(prior.style.diagonalBorder)===JSON.stringify(border))continue;
    const {style,...rest}=prior??{value:{kind:'blank' as const}},nextStyle={...style};
    if(border===null)delete nextStyle.diagonalBorder;else nextStyle.diagonalBorder=cloneData(border);
    const next:Cell={...rest,...(Object.keys(nextStyle).length?{style:nextStyle}:{})};
    if(next.value.kind==='blank'&&Object.keys(next).length===1)delete cells[key];else cells[key]=next;
  }
  return cellsCommand(snapshot,index,cells);
}
export function setDimensions(snapshot:DocumentSnapshot, sheetId:string, axis:Axis, start:number, count:number, dimension:Dimension):DocumentCommand {
  const index = sheetIndex(snapshot, sheetId), maximum = axis === "rows" ? 1048576 : 16384;
  assert(Number.isSafeInteger(start) && start >= 1 && Number.isSafeInteger(count) && count > 0 && count <= 1e5 && start + count - 1 <= maximum, "invalid", "Invalid dimension selection");
  assert(axis === "rows" ? dimension.width === void 0 : dimension.height === void 0, "invalid", "Wrong dimension property");
  const values = { ...book(snapshot).sheets[index][axis] };
  for (let i = start; i < start + count; i++) values[String(i)] = { ...values[String(i)], ...dimension };
  return edit(snapshot, [{ op: "set", path: ["sheets", index, axis], value: values }]);
}
/** Change hidden dimensions atomically, preserving stored size and content.
 * Exposing existing hidden dimensions does not require dense writes. */
export function setSheetDimensionsHidden(snapshot:DocumentSnapshot,sheetId:string,axis:Axis,start:number,count:number,hidden:boolean,maximum:number):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),sheet=book(snapshot).sheets[index]!,limit=axis==='rows'?1048576:16384;
 assert(typeof hidden==='boolean'&&Number.isSafeInteger(maximum)&&maximum>=1&&maximum<=limit,'invalid','Invalid native dimension limit');
 assert(Number.isSafeInteger(start)&&Number.isSafeInteger(count)&&start>=1&&count>=1&&start+count-1<=maximum,'invalid','Invalid dimension selection');
 const old=sheet[axis],values={...old};
 if(hidden){
  assert(count<=100000,'limit','Hidden dimension edit exceeds budget');
  const outside=Object.entries(old).filter(([key,d])=>d.hidden&&Number(key)<=maximum&&(Number(key)<start||Number(key)>=start+count)).length;
  assert(outside+count<maximum,'invalid','At least one dimension must remain visible');
  for(let i=start;i<start+count;i++)values[String(i)]={...values[String(i)],hidden:true};
 }else for(const [key,d]of Object.entries(old))if(d.hidden&&Number(key)>=start&&Number(key)<start+count){const {hidden,...rest}=d;if(Object.keys(rest).length)values[key]=rest;else delete values[key];}
 return edit(snapshot,[{op:'set',path:['sheets',index,axis],value:values}]);
}
/** Extend a rectangular seed along one axis, repeating full seed cells and
 * shifting relative formulas. A one-dimensional two-or-more-number arithmetic
 * seed extends its series. Nonblank destinations require explicit confirmation.
 * No hidden/merged/table/filter fill. */
export function extendCellFill(snapshot:DocumentSnapshot,sheetId:string,seed:CellRange,expanded:CellRange,overwrite=false):DocumentCommand{
 assertCellRange(seed,100000);assertCellRange(expanded,100000);
 const vertical=expanded.column===seed.column&&expanded.columnCount===seed.columnCount&&expanded.rowCount>seed.rowCount&&(expanded.row===seed.row||expanded.row+expanded.rowCount===seed.row+seed.rowCount);
 const horizontal=expanded.row===seed.row&&expanded.rowCount===seed.rowCount&&expanded.columnCount>seed.columnCount&&(expanded.column===seed.column||expanded.column+expanded.columnCount===seed.column+seed.columnCount);
 assert(vertical||horizontal,'invalid','Extend the seed along one axis in one direction');
 const sheet=book(snapshot).sheets[sheetIndex(snapshot,sheetId)]!;
 assert(!sheet.autoFilter?.criteria.length&&!sheet.merges.some(m=>overlap(m,expanded))&&!sheet.tables?.some(t=>overlap(t.range,expanded)),'unsupported','Fill requires an ordinary unmerged, unfiltered range');
 assert(!Object.entries(sheet.rows).some(([r,d])=>d.hidden&&Number(r)>=expanded.row&&Number(r)<expanded.row+expanded.rowCount)&&!Object.entries(sheet.columns).some(([c,d])=>d.hidden&&Number(c)>=expanded.column&&Number(c)<expanded.column+expanded.columnCount),'unsupported','Fill cannot cross hidden rows or columns');
 const count=vertical?seed.rowCount:seed.columnCount,cross=vertical?seed.columnCount:seed.rowCount;
 let series:{start:number;step:number}|undefined;
 if(cross===1&&count>=2){
  const values=Array.from({length:count},(_,i)=>sheet.cells[cellKey(seed.row+(vertical?i:0),seed.column+(horizontal?i:0))]?.value);
  if(values.every(v=>v?.kind==='number')){
   const numbers=values.map(v=>(v as {value:number}).value),start=numbers[0]!,step=numbers[1]!-start;
   if(Number.isFinite(step)&&numbers.every((v,i)=>Math.abs(v-(start+i*step))<=Math.max(1,Math.abs(v))*1e-12))series={start,step};
  }
 }
 const edits:CellEdit[]=[];
 for(let r=expanded.row;r<expanded.row+expanded.rowCount;r++)for(let c=expanded.column;c<expanded.column+expanded.columnCount;c++){
  if(inside(seed,r,c))continue;
  const old=sheet.cells[cellKey(r,c)];
  assert(overwrite||!old||old.value.kind==='blank','conflict','Fill would overwrite existing data');
  const offset=vertical?r-seed.row:c-seed.column,repeat=((offset%count)+count)%count,sr=vertical?seed.row+repeat:r,sc=horizontal?seed.column+repeat:c,source=sheet.cells[cellKey(sr,sc)];
  let cell=source?cloneData(source) as Cell:null;
  if(series){const value=series.start+offset*series.step;assert(Number.isFinite(value),'invalid','Series overflow');cell={...(cell??{}),value:{kind:'number',value}};}
  else if(cell?.value.kind==='formula')cell={...cell,value:{kind:'formula',source:shiftFormula(cell.value.source,r-sr,c-sc,{document:book(snapshot),sheetId})}};
  edits.push({row:r,column:c,cell});
 }
 return setCells(snapshot,sheetId,edits);
}
export function fillCells(snapshot:DocumentSnapshot, sheetId:string, range:CellRange, direction:"down"|"right"):DocumentCommand {
  assertCellRange(range, 1e5);
  const index = sheetIndex(snapshot, sheetId), sheet = book(snapshot).sheets[index];
  assert(!sheet.merges.some((m) => overlap(m, range)), "unsupported", "Unmerge the fill range first");
  const cells = { ...sheet.cells };
  for (let r = range.row; r < range.row + range.rowCount; r++) for (let c = range.column; c < range.column + range.columnCount; c++) {
    const sr = direction === "down" ? range.row : r, sc = direction === "right" ? range.column : c, source = sheet.cells[cellKey(sr, sc)], key = cellKey(r, c);
    if (!source) delete cells[key];
    else cells[key] = source.value.kind === "formula" ? { ...source, value: { kind: "formula", source: shiftFormula(source.value.source, r - sr, c - sc,{document:book(snapshot),sheetId}) } } : source;
  }
  return cellsCommand(snapshot, index, cells);
}
export function parseTsv(text2:string):string[][] {
  assert(text2.length <= 8 * 1024 * 1024, "limit", "Clipboard text budget exceeded");
  const rows:string[][] = [];
  let row:string[] = [], field = "", quoted = false, closed = false, count = 0;
  const nextField = () => {
    assert(++count <= 1e5 && field.length <= 32767, "limit", "Clipboard cell budget exceeded");
    row.push(field);
    field = "";
    closed = false;
  };
  const nextRow = () => {
    nextField();
    rows.push(row);
    row = [];
  };
  for (let i = 0; i < text2.length; i++) {
    const ch = text2[i];
    if (quoted) {
      if (ch === '"') {
        if (text2[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          quoted = false;
          closed = true;
        }
      } else field += ch;
      continue;
    }
    if (ch === '"' && field === "" && !closed) {
      quoted = true;
      continue;
    }
    if (ch === "	") {
      nextField();
      continue;
    }
    if (ch === "\r" || ch === "\n") {
      if (ch === "\r" && text2[i + 1] === "\n") i++;
      nextRow();
      continue;
    }
    assert(!closed, "invalid", "Unexpected text after quoted clipboard cell");
    field += ch;
  }
  assert(!quoted, "invalid", "Unterminated clipboard field");
  if (field.length || row.length || !rows.length || !/[\r\n]$/.test(text2)) nextRow();
  const width = rows.reduce((max, row2) => Math.max(max, row2.length), 0);
  assert(width * rows.length <= 1e5, "limit", "Rectangular clipboard cell budget exceeded");
  for (const row2 of rows) while (row2.length < width) row2.push("");
  return rows;
}
export function pasteTsv(snapshot:DocumentSnapshot, sheetId:string, row:number, column:number, text2:string, options:CellInputOptions = {}):DocumentCommand {
  const matrix = parseTsv(text2);
  assertCellRange({ row, column, rowCount: matrix.length, columnCount: matrix[0].length }, 1e5);
  const sheet = book(snapshot).sheets[sheetIndex(snapshot, sheetId)], edits = [];
  for (let r = 0; r < matrix.length; r++) for (let c = 0; c < matrix[r].length; c++) {
    const text3 = matrix[r][c], key = cellKey(row + r, column + c), previous = sheet.cells[key];
    edits.push({ row: row + r, column: column + c, cell: cellFromInput(text3, options, previous) });
  }
  return setCells(snapshot, sheetId, edits);
}
export function exportTsv(document2:WorkbookSnapshot, sheetId:string, range:CellRange, options:{formulas?:boolean;calculation?:Pick<CalculationResult,'get'>&Partial<CalculationResult>;excludedRows?:ReadonlySet<number>} = {}):string {
  assertCellRange(range, 1e5);
  const sheet = document2.sheets.find((s) => s.id === sheetId);
  assert(sheet, "invalid", "Sheet does not exist");
  const rows = [];
  const quote = (text2:string) => /[\t\r\n"]/.test(text2) ? `"${text2.replaceAll('"', '""')}"` : text2;
  for (let r = range.row; r < range.row + range.rowCount; r++) {
    if(options.excludedRows?.has(r))continue;
    const cells = [];
    for (let c = range.column; c < range.column + range.columnCount; c++) {
      const cell = sheet.cells[cellKey(r, c)];
      const text2 = isHiddenFormula(sheet,r,c)&&options.calculation?.get(sheetId,r,c)?.state!=='valid' ? '' : cell?.value.kind === "formula" && options.formulas && !isHiddenFormula(sheet,r,c) ? cell.value.source : formatCell(cell, options.calculation?.get(sheetId, r, c), { dateSystem: document2.dateSystem });
      cells.push(quote(text2));
    }
    rows.push(cells.join("	"));
  }
  return rows.join("\r\n");
}

export function setSheetView(snapshot:DocumentSnapshot,sheetId:string,view:SheetView):DocumentCommand{
  const index=sheetIndex(snapshot,sheetId), sheet=book(snapshot).sheets[index];
  return edit(snapshot,[{op:'set',path:['sheets',index,'view'],value:{...sheet.view,...view}}]);
}

function conditionalEdit(snapshot:DocumentSnapshot,operations:PatchOperation[]):DocumentCommand{
 const command=edit(snapshot,operations),candidate=previewModelPatch(snapshot,command).document;
 assert(candidate.kind==='sheets','invalid','Expected workbook');validateConditionalProfile(candidate);return command;
}
/** A rule is an address-bound worksheet property, not direct cell formatting. */
export function addConditionalRule(snapshot:DocumentSnapshot,sheetId:string,rule:ConditionalRuleInput):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),rules=book(snapshot).sheets[index]!.conditionalRules??[];
 const priority=rules.reduce((n,r)=>Math.max(n,r.priority),0)+1;
 return conditionalEdit(snapshot,[{op:'set',path:['sheets',index,'conditionalRules'],value:[...rules,{...rule,priority}]}]);
}
export function replaceConditionalRule(snapshot:DocumentSnapshot,sheetId:string,priority:number,rule:ConditionalRuleInput):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),rules=book(snapshot).sheets[index]!.conditionalRules??[];
 assert(rules.some(r=>r.priority===priority),'invalid','Conditional rule not found');
 return conditionalEdit(snapshot,[{op:'set',path:['sheets',index,'conditionalRules'],value:rules.map(r=>r.priority===priority?{...rule,priority}:r)}]);
}
export function moveConditionalRule(snapshot:DocumentSnapshot,sheetId:string,priority:number,direction:-1|1):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),rules=[...(book(snapshot).sheets[index]!.conditionalRules??[])];
 const at=rules.findIndex(r=>r.priority===priority),target=at+direction;assert(at>=0&&target>=0&&target<rules.length,'invalid','Conditional priority boundary');
 [rules[at],rules[target]]=[rules[target]!,rules[at]!];
 return conditionalEdit(snapshot,[{op:'set',path:['sheets',index,'conditionalRules'],value:rules.map((r,i)=>({...r,priority:i+1}))}]);
}
export function removeConditionalRule(snapshot:DocumentSnapshot,sheetId:string,priority:number):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),rules=book(snapshot).sheets[index]!.conditionalRules??[],remaining=rules.filter(r=>r.priority!==priority);
 assert(remaining.length<rules.length,'invalid','Conditional rule not found');
 return conditionalEdit(snapshot,[remaining.length?{op:'set',path:['sheets',index,'conditionalRules'],value:remaining}:{op:'delete',path:['sheets',index,'conditionalRules']}]);
}

/** Create a standard chart from one category column and adjacent value
 * columns. First row is the header; the remaining rows are data. */
export function addSheetChart(snapshot:DocumentSnapshot,sheetId:string,range:CellRange,kind:SheetChart['kind'],options:SheetChartOptions={},appearance?:{anchor?:Partial<SheetChart['anchor']>;colors?:readonly (string|undefined)[]}):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),sheet=book(snapshot).sheets[index]!;
 assertCellRange(range,170000);assert(range.rowCount>=2&&range.rowCount<=10001&&range.columnCount>=2&&range.columnCount<=(kind==='pie'||kind==='doughnut'?2:17),'invalid','Select headers, one category column and value columns');
 const categories={row:range.row+1,column:range.column,rowCount:range.rowCount-1,columnCount:1};
 const series=Array.from({length:range.columnCount-1},(_,i)=>({label:{row:range.row,column:range.column+i+1},values:{...categories,column:range.column+i+1}}));
 const column=Math.min(16384,range.column+range.columnCount+1),height=2700000,width=5400000,rowHeight=sheet.defaultGeometry?.rowHeight??24*9525;
 let row=range.row;
 // Place successive charts below overlapping chart anchors using the
 // existing default geometry approximation. Never stack at one point.
 for(const existing of sheet.charts??[]){const a=existing.anchor,columns=Math.ceil(a.width/(sheet.defaultGeometry?.columnWidth??104*9525)),currentColumns=Math.ceil(width/(sheet.defaultGeometry?.columnWidth??104*9525));
  if(column<a.column+columns&&a.column<column+currentColumns)row=Math.max(row,a.row+Math.ceil((a.offsetY+a.height)/rowHeight)+1);
 }
 assert(row<=1048576,'unsupported','No room for a new chart anchor');
 const chart:SheetChart={kind,categories,series:series.map((s,i)=>({...s,...appearance?.colors?.[i]?{color:appearance.colors[i]}:{}})),...options,...kind==='combo'?{comboColumnCount:options.comboColumnCount??1}:{},anchor:{row,column,offsetX:0,offsetY:0,width,height,...appearance?.anchor}};
 const command=edit(snapshot,[{op:'set',path:['sheets',index,'charts'],value:[...sheet.charts??[],chart]}]);previewModelPatch(snapshot,command);return command;
}
/** Change the chart kind without moving it or replacing its source series. */
export function changeSheetChartKind(snapshot:DocumentSnapshot,sheetId:string,chartIndex:number,kind:SheetChart['kind']):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),chart=book(snapshot).sheets[index]!.charts?.[chartIndex];
 assert(Number.isSafeInteger(chartIndex)&&chartIndex>=0&&chart,'invalid','Chart not found');
 assert(['column','line','pie','bar','area','doughnut','scatter','combo'].includes(kind),'invalid','Unknown chart kind');
 if(chart.kind===kind)return edit(snapshot,[]);
 const next=cloneData(chart) as SheetChart;next.kind=kind;
 if(kind!=='combo'){delete next.comboColumnCount;delete next.secondaryAxis;}else next.comboColumnCount=1;
 if(kind!=='doughnut')delete next.holeSize;
 if(kind==='pie'||kind==='doughnut'){assert(chart.series.length===1,'unsupported','Circular charts require one series');delete next.xAxis;delete next.yAxis;next.series.forEach(s=>delete s.color);}
 else if(kind!=='scatter'&&next.xAxis){const title=next.xAxis.title;if(title)next.xAxis={title};else delete next.xAxis;}
 return updateSheetChart(snapshot,sheetId,chartIndex,next);
}
export function updateSheetChart(snapshot:DocumentSnapshot,sheetId:string,chartIndex:number,chart:SheetChart):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),old=book(snapshot).sheets[index]!.charts?.[chartIndex];
 assert(Number.isSafeInteger(chartIndex)&&chartIndex>=0&&old,'invalid','Chart not found');
 const command=edit(snapshot,[{op:'set',path:['sheets',index,'charts',chartIndex],value:chart}]);previewModelPatch(snapshot,command);return command;
}
export function removeSheetChart(snapshot:DocumentSnapshot,sheetId:string,chartIndex:number):DocumentCommand{
 const index=sheetIndex(snapshot,sheetId),charts=book(snapshot).sheets[index]!.charts??[];
 assert(Number.isSafeInteger(chartIndex)&&chartIndex>=0&&chartIndex<charts.length,'invalid','Chart not found');
 const next=charts.filter((_,i)=>i!==chartIndex);
 return edit(snapshot,[next.length?{op:'set',path:['sheets',index,'charts'],value:next}:{op:'delete',path:['sheets',index,'charts']}]);
}

/** Apply a source-defined named style. Its current effective properties
 * are materialized in the cell while the native style association remains. */
export function applyNamedCellStyle(snapshot:DocumentSnapshot,sheetId:string,range:CellRange,name:string):DocumentCommand{
 assertCellRange(range,100000);
 const d=book(snapshot),index=sheetIndex(snapshot,sheetId),sheet=d.sheets[index]!,definition=d.namedCellStyles?.find(s=>s.name===name);
 assert(name==='Normal'||definition,'invalid','Unknown named cell style');
 const cells={...sheet.cells};
 for(let row=range.row;row<range.row+range.rowCount;row++)for(let column=range.column;column<range.column+range.columnCount;column++){
  const key=cellKey(row,column),prior=cells[key]??{value:{kind:'blank' as const}};
  // Named styles are cell-level styles; retain explicit inline rich runs.
  const {style,styleId,namedStyle,numberFormat,...rest}=prior;
  cells[key]={...rest,...(definition?{namedStyle:definition.name,...(definition.style?{style:definition.style}:{}),...(definition.numberFormat?{numberFormat:definition.numberFormat}:{})}:{})};
 }
 return cellsCommand(snapshot,index,cells);
}
