import {registerWorkspaceCleanup} from './workspace-lifecycle.js';
import {sheetsPrintDialog} from './sheets-print-dialog.js';
import {advancedDataDialog,advancedDataKeys,type AdvancedDataMode} from './sheets-advanced-data-dialog.js';
import {installFormulaAssistance,type FormulaArgumentSession} from './formula-assistance-ui.js';
import {createFormulaPreview} from './sheets-formula-preview.js';
import {blockedSpillEdit} from './sheets-spill-edits.js';
import {installRibbon,ribbonNodes,type RibbonState,decorateOfficeButton} from './office-ribbon.js';
import {openOfficeContextMenu,contextMenuShortcut,contextAnchor,type ContextCommand} from './office-context-menu.js';
/** Recovered M3 virtualized worksheet workspace. */
import { OfficeError, EMU_PER_CSS_PIXEL } from '@office-ex/contracts';
import { patchCommand,canEditProtectedCell,isHiddenFormula,hasHiddenFormulas,type SheetEditRange, type DocumentSnapshot, type DocumentCommand, type Color, type CellStyle, type CellBorderLine, type SheetView,type ConditionalOperator,type ConditionalRuleInput,type ConditionalThreshold,type ConditionalIconSet,CONDITIONAL_ICON_SETS,type SheetChart,type SheetChartAxis,type SheetChartOptions,type PivotAggregate,type PivotScalar,type SheetValidationRule,type SheetValidationType,type DeepReadonly } from '@office-ex/core';
import { setCellProtection,protectWorksheet,protectWorkbook,unprotect, createPivotTable,updatePivotTable,removePivotTable,refreshPivotTable,pivotLayout,pivotOwns,readPivotSource,type PivotLayout,type PivotSource, changeValidationRule,validationAt,validationListChoices,dateToSerial, tracePrecedents,traceDependents,findFormulaIssues,type AuditReference,type AuditCell,type CalculationTrace,type CalculationTraceStep, changeDefinedName,definedNameUsage,definedNameKey, addSheet, duplicateSheet, pasteCellsSpecial, fillNumericSeries, extendCellFill, suggestAutoSum, renameSheet, deleteSheet, moveSheet, insertRows, deleteRows, insertColumns, deleteColumns, mergeCells, unmergeCells, clearCells, copyCells, formatCells, setCellDiagonalBorder, applyNamedCellStyle, addConditionalRule, replaceConditionalRule, moveConditionalRule, removeConditionalRule, conditionalCellStyle,type ConditionalAppearance, addSheetChart, removeSheetChart, changeSheetChartKind, updateSheetChart, setDimensions, setSheetDimensionsHidden, fillCells, pasteTsv, exportTsv, setCells, cellFromInput, formatCell, formatCellValue, calculationKey, createWorkerCalculationUpdate, type CalculationVersion, localizeFormula, regionalCurrencyFormat, regionalNumericSource, type CellRange, type WorkbookSnapshot, type CalculationCell, type CalculatedValue, type CellInputOptions } from '@office-ex/sheets';
import type { MessageKey } from '@office-ex/i18n';
import { GridAxis, columnLabel, cellLabel } from './sheets-geometry.js';
import {sheetsFindDialog,type SheetsFindState} from './sheets-find-dialog.js';
import {sheetsDataDialog,type SheetsDataState} from './sheets-data-dialog.js';
import {assertCellRange,currentDataRegion,sortDataRows,filterDataRows,setNativeAutoFilter,clearNativeAutoFilter,createDataTable,removeDataTable,summarizeSelection,type SelectionStatistics,type DataFilter,type FilterResult} from '@office-ex/sheets';

type CellSnapshot = WorkbookSnapshot['sheets'][number]['cells'][string];
type SheetViewportState = Pick<SheetsViewState,'row'|'column'|'anchorRow'|'anchorColumn'|'scrollLeft'|'scrollTop'>;
export interface SheetsViewState extends RibbonState {
  sheetId?:string; row:number; column:number; anchorRow:number; anchorColumn:number;
  scrollLeft:number; scrollTop:number; inputMode:'canonical'|'regional';
  sheetViews?:Map<string,SheetViewportState>; formulaExpanded?:boolean;
  calculation?:Map<string,CalculationCell>; calculatedRevision?:number;
  conditional?:Map<string,DeepReadonly<ConditionalAppearance>>;conditionalIncomplete?:boolean;
  calculating?:boolean; calculationError?:boolean; onCalculation?:()=>void;
  calculationTransport?:{kind:'full'|'delta';changedCells:number};
  cachedValues?:[string,CalculatedValue][]; cachedSources?:[string,string][];
  unsupportedFormulas?:string[]; flush?:()=>boolean;
  navigate?: (row:number, column:number, endRow:number, endColumn:number, focusGrid:boolean)=>void;
  find?:SheetsFindState;
  dataDialog?:SheetsDataState;
  filters?:Map<string,DataFilter>;
  auditTrace?:{documentId:string;revision:number;mode:'precedents'|'dependents';references:readonly AuditReference[]};
  auditNavigate?:AuditCell;
}
export interface SheetsHost {
  openWebLink?(url:string):void;
  rtdToggle?():void;
  rtdConnected?:string;
  snapshot():DocumentSnapshot;
  execute(command:DocumentCommand):boolean;
  render():void; error(error:unknown):void;
  composing():boolean; setComposing(value:boolean):void;
  t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;
  locale():string; isCurrent():boolean; readOnly?:boolean; format?:'xls'|'xlsx'|'oex';
}
interface RunningCalculation { worker:Worker;documentId:string;request:number;revision:number;busy:boolean;state:SheetsViewState;timer?:ReturnType<typeof setTimeout>;previous?:CalculationVersion;sentValues?:SheetsViewState['cachedValues'];sentSources?:SheetsViewState['cachedSources'] }
interface RenderedCell {
  node:HTMLDivElement;text:Text;row?:number;column?:number;result?:CalculationCell;revision?:number;
  styleId?:string;directStyle?:CellSnapshot['style'];styleApplied?:boolean;conditionalSignature?:string;
}
let running:RunningCalculation|undefined;
var requestId = 0;
let copied:{nonce:string;documentId:string;contentId:string;sheetId:string;range:CellRange}|undefined;
export function releaseSheetCalculation(documentId?:string):void {
  if (!running || documentId && running.documentId !== documentId) return;
  running.worker.terminate();
  clearTimeout(running.timer);
  running.state.calculating = false;
  running = void 0;
}
function recalculate(host:SheetsHost, state2:SheetsViewState, force = false):void {
  const snapshot = host.snapshot();
  if (snapshot.document.kind !== "sheets") return;
  if (host.readOnly && state2.unsupportedFormulas?.length) {
    releaseSheetCalculation();
    state2.calculation = new Map((state2.cachedValues ?? []).map(([key, value]) => [key, { state: "unsupported", reason: "unsupported-syntax", value }]));
    state2.calculatedRevision = snapshot.revision;state2.conditional=undefined;state2.conditionalIncomplete=false;
    state2.calculating = false;
    state2.calculationError = false;
    return;
  }
  if (!force && state2.calculatedRevision === snapshot.revision) return;
  if (running?.documentId === snapshot.document.documentId && running.revision === snapshot.revision && running.busy) return;
  if (running && (running.documentId !== snapshot.document.documentId || running.busy || force)) releaseSheetCalculation();
  if (!running) {
    const worker = new Worker(new URL("./sheets-recalc-worker.js", import.meta.url), { type: "module" });
    running = { worker, documentId: snapshot.document.documentId, request: 0, revision: -1, busy: false, state: state2 };
  }
  const current = running, id = ++requestId,document=snapshot.document;
  const update=createWorkerCalculationUpdate(current.previous,document,snapshot.revision);
  current.request = id;
  current.revision = snapshot.revision;
  current.busy = true;
  current.state = state2;
  state2.calculating = true;
  state2.calculationError = false;
  current.worker.onmessage = (event) => {
    if (running !== current || event.data.id !== id || event.data.revision !== snapshot.revision) return;
    clearTimeout(current.timer);
    current.busy = false;
    if(event.data.ok){current.previous={document,revision:snapshot.revision};current.sentValues=sentValues;current.sentSources=sentSources;}
    else {current.previous=undefined;current.sentValues=undefined;current.sentSources=undefined;}
    state2.calculating = false;
    if (host.isCurrent() && host.snapshot().revision === snapshot.revision) {
      state2.calculationError = !event.data.ok;
      state2.calculatedRevision = event.data.ok ? snapshot.revision : void 0;
      if (event.data.ok){state2.calculation=new Map(event.data.cells);state2.conditional=new Map(event.data.conditional??[]);state2.conditionalIncomplete=!!event.data.conditionalIncomplete;}
    }
    state2.onCalculation?.();
  };
  current.worker.onerror = () => {
    if (running !== current) return;
    releaseSheetCalculation();
    state2.calculationError = true;
    state2.onCalculation?.();
  };
  current.timer = setTimeout(() => {
    if (running !== current || !current.busy) return;
    releaseSheetCalculation();
    state2.calculationError = true;
    state2.onCalculation?.();
  }, 12e3);
  const sentValues=state2.cachedValues,sentSources=state2.cachedSources;
  const transfers:Transferable[]=update.kind==='packed-full'?update.sheets.map(s=>s.numbers.buffer):[];
  // Read counts before transferring (the newly allocated buffers detach).
  state2.calculationTransport={kind:update.kind==='delta'?'delta':'full',changedCells:update.kind==='delta'?update.sheets.reduce((n,s)=>n+s.changes.length,0):update.kind==='packed-full'?update.sheets.reduce((n,s)=>n+s.numbers.length/2+s.other.length,0):update.document.sheets.reduce((n,s)=>n+Object.keys(s.cells).length,0)};
  current.worker.postMessage({id,revision:snapshot.revision,update,conditionalRules:document.sheets.filter(s=>s.conditionalRules?.length).map(s=>({sheetId:s.id,rules:s.conditionalRules})),maxRows:host.format==='xls'?65536:1048576,maxColumns:host.format==='xls'?256:16384,
    ...(update.kind!=='delta'||current.sentValues!==sentValues?{cachedValues:sentValues??[]}:{}),
    ...(update.kind!=='delta'||current.sentSources!==sentSources?{cachedSources:sentSources??[]}:{})},transfers);
}
const styleColor = (color:Color|undefined) => color?.kind === "rgba" ? `rgba(${color.red},${color.green},${color.blue},${color.alpha / 255})` : "var(--text)";
const rgb = (value:string):Color => ({ kind: "rgba", red: parseInt(value.slice(1, 3), 16), green: parseInt(value.slice(3, 5), 16), blue: parseInt(value.slice(5, 7), 16), alpha: 255 });
function colorHex(color:Color|undefined, fallback:string):string {
  return color?.kind === "rgba" ? "#" + [color.red, color.green, color.blue].map((x) => x.toString(16).padStart(2, "0")).join("") : fallback;
}
function rangeOf(state2:SheetsViewState):CellRange {
  return { row: Math.min(state2.row, state2.anchorRow), column: Math.min(state2.column, state2.anchorColumn), rowCount: Math.abs(state2.row - state2.anchorRow) + 1, columnCount: Math.abs(state2.column - state2.anchorColumn) + 1 };
}
function contains2(range:CellRange, row:number, column:number):boolean {
  return row >= range.row && row < range.row + range.rowCount && column >= range.column && column < range.column + range.columnCount;
}
export function sheetsWorkspace(host:SheetsHost, state2:SheetsViewState):HTMLElement {
  const snapshot = host.snapshot();
  if (snapshot.document.kind !== "sheets") throw new OfficeError("invalid", "Expected a workbook");
  const model:WorkbookSnapshot = snapshot.document;
  if (state2.cachedValues && !state2.cachedSources) state2.cachedSources = model.sheets.flatMap((s) => Object.entries(s.cells).filter(([, cell]) => cell.value.kind === "formula").map(([key, cell]) => [s.id + "!" + key, cell.value.kind === "formula" ? cell.value.source : ""]));
  const sheet = model.sheets.find((x) => x.id === state2.sheetId) ?? model.sheets[0];
  state2.sheetViews??=new Map();
  const sheetIds=new Set(model.sheets.map(s=>s.id));
  for(const id of state2.sheetViews.keys())if(!sheetIds.has(id))state2.sheetViews.delete(id);
  if(state2.sheetId!==sheet.id)Object.assign(state2,state2.sheetViews.get(sheet.id)??{row:1,column:1,anchorRow:1,anchorColumn:1,scrollLeft:0,scrollTop:0});
  state2.sheetId = sheet.id;
  function executeCommand(command:DocumentCommand):boolean{
    if(argumentSessionActive&&!argumentCommitting)return false;
    const blocked=blockedSpillEdit(host.snapshot(),command,state2.calculation);
    if(blocked)throw new OfficeError('unsupported',host.t('formulaSpillReadOnly',{address:cellLabel(blocked.row,blocked.column)}));
    return host.execute(command);
  }
  function currentSpill(row=state2.row,column=state2.column){
    const spill=state2.calculation?.get(calculationKey(sheet.id,row,column))?.spill;
    if(!spill||sheet.cells[spill.anchor.row+':'+spill.anchor.column]?.value.kind!=='formula')return;
    return spill;
  }
  function assertSpillAnchor(row=state2.row,column=state2.column):void{
    const spill=currentSpill(row,column);if(spill&&(spill.rowOffset||spill.columnOffset))throw new OfficeError('unsupported',host.t('formulaSpillReadOnly',{address:cellLabel(spill.anchor.row,spill.anchor.column)}));
  }
  function partialSpill(range:CellRange):boolean{
    for(const result of state2.calculation?.values()??[]){const s=result.spill;if(s?.anchor.sheetId!==sheet.id||!s.rowOffset&&!s.columnOffset)continue;if(contains2(range,s.anchor.row+s.rowOffset,s.anchor.column+s.columnOffset)&&!contains2(range,s.anchor.row,s.anchor.column))return true;}return false;
  }
  const opaque = new Set(state2.unsupportedFormulas ?? []);
  const limits = host.format === "xls" ? { rows: 65536, columns: 256 } : { rows: 1048576, columns: 16384 };
  state2.row = Math.max(1, Math.min(state2.row, limits.rows));
  state2.column = Math.max(1, Math.min(state2.column, limits.columns));
  state2.anchorRow = Math.max(1, Math.min(state2.anchorRow, limits.rows));
  state2.anchorColumn = Math.max(1, Math.min(state2.anchorColumn, limits.columns));
  const nativeMode=host.format!=='xls'&&!host.readOnly;
  const effectiveFilters=new Map<string,DataFilter>(state2.filters??[]);
  for(const target of model.sheets)if(target.autoFilter?.criteria.length)effectiveFilters.set(target.id,target.autoFilter);
  const filterResults=new Map<string,FilterResult>(),excludedRows=new Map<string,ReadonlySet<number>>();
  for(const [id,filter] of effectiveFilters){
    const target=model.sheets.find(s=>s.id===id);
    if(!target){state2.filters?.delete(id);continue;}
    try{
      const result=filterDataRows(snapshot,id,filter);
      filterResults.set(id,result);
      const hidden=new Set(result.hidden);
      for(const [row,dimension]of Object.entries(target.rows))if(dimension.hidden)hidden.add(Number(row));
      excludedRows.set(id,hidden);
    }catch{state2.filters?.delete(id);} // A structural undo may invalidate a temporary filter.
  }
  const filterResult=filterResults.get(sheet.id),filteredRows=excludedRows.get(sheet.id);
  function visibleRow(row:number,direction=1):number{
    row=Math.max(1,Math.min(row,limits.rows));
    if(!filteredRows?.has(row))return row;
    const start=row;
    while(row>=1&&row<=limits.rows&&filteredRows.has(row))row+=direction;
    if(row>=1&&row<=limits.rows)return row;
    row=start;
    while(row>=1&&row<=limits.rows&&filteredRows.has(row))row-=direction;
    return row>=1&&row<=limits.rows?row:start;
  }
  if(filteredRows?.has(state2.row)){state2.row=visibleRow(state2.row);state2.anchorRow=state2.row;}
  if(filteredRows?.has(state2.anchorRow))state2.anchorRow=visibleRow(state2.anchorRow);
  const t = host.t, root2 = document.createElement("section");
  root2.className = "sheets-workspace";
  root2.id = "sheets-workspace";
  root2.dataset.sheetId=sheet.id;
  const make = <K extends keyof HTMLElementTagNameMap>(tag:K, value = "", className = ""):HTMLElementTagNameMap[K] => {
    const node = document.createElement(tag);
    node.textContent = value;
    if (className) node.className = className;
    return node;
  };
  const guard = (action:()=>unknown) => {
    try {
      if (!flush()) return;
      action();
    } catch (error) {
      host.error(error);
    }
  };
  const changed = (command:DocumentCommand):boolean => {
    if (host.readOnly) return false;
    if(filterResult){
      // Do not change hidden cells accidentally. Ordinary one-cell operations
      // remain available; bulk operations require explicitly clearing the view.
      const index=model.sheets.findIndex(s=>s.id===sheet.id);
      const safe=command.type==='model.patch'&&command.payload.operations.every(op=>op.path.length===4&&op.path[0]==='sheets'&&op.path[1]===index&&op.path[2]==='cells'&&op.path[3]===state2.row+':'+state2.column&&!filteredRows?.has(state2.row));
      if(!safe)throw new OfficeError('unsupported',t('dataClearFirst'));
    }
    const ok = executeCommand(command);
    if (ok) {
      state2.calculatedRevision = void 0;
      host.render();
    }
    return ok;
  };
  const button = (key:MessageKey, id:string, action:()=>unknown, disabled = Boolean(host.readOnly)):HTMLButtonElement => {
    const node = make("button", t(key));
    node.type = "button";
    node.id = id;
    node.disabled = disabled;
    node.onclick = () => guard(action);
    return node;
  };
  const label = (key:MessageKey, control:HTMLElement):HTMLLabelElement => {
    const wrapper = make("label");
    wrapper.append(make("span", t(key)), control);
    control.setAttribute("aria-label", t(key));
    return wrapper;
  };
  const toolbar = make("div", "", "sheets-formatbar");
  toolbar.setAttribute("aria-label", t("sheetFormatting"));
  function openFind(){
    if(hasHiddenFormulas(model))throw new OfficeError('unsupported',t('sheetProtectionHiddenTools'));
    if(host.composing()||state2.dataDialog)return;
    const state=state2.find??={open:false,query:'',replacement:'',scope:'sheet',sheetId:sheet.id,matchCase:false,wholeCell:false,searched:false,page:0};
    if(state.open)return;
    state.open=true;state.sheetId=state2.sheetId??sheet.id;state.selected=undefined;state.searched=false;state.feedback=undefined;state.page=0;
    host.render();
  }
  toolbar.append(button('cellFindReplace','sheet-find-open',openFind,false));
  root2.addEventListener('keydown',event=>{
    if(event.isComposing||host.composing()||state2.find?.open||state2.dataDialog||(event.target instanceof Element&&event.target.closest('dialog')))return;
    const key=event.key.toLowerCase();
    if((event.ctrlKey||event.metaKey)&&key==='f'||event.ctrlKey&&key==='h'||event.metaKey&&event.shiftKey&&key==='h'){
      event.preventDefault();event.stopPropagation();if(flush())openFind();
    }
  },true);
  const selectionRange = () => {
    let range = rangeOf(state2), changed2 = true;
    while (changed2) {
      changed2 = false;
      for (const merge of sheet.merges) {
        if (merge.row >= range.row + range.rowCount || range.row >= merge.row + merge.rowCount || merge.column >= range.column + range.columnCount || range.column >= merge.column + merge.columnCount) continue;
        const row = Math.min(range.row, merge.row), column = Math.min(range.column, merge.column), rowEnd = Math.max(range.row + range.rowCount, merge.row + merge.rowCount), columnEnd = Math.max(range.column + range.columnCount, merge.column + merge.columnCount);
        if (row !== range.row || column !== range.column || rowEnd !== range.row + range.rowCount || columnEnd !== range.column + range.columnCount) {
          range = { row, column, rowCount: rowEnd - row, columnCount: columnEnd - column };
          changed2 = true;
        }
      }
    }
    return range;
  };
  function dataRange():CellRange{
    const selected=selectionRange();
    const table=sheet.tables?.find(t=>contains2(t.range,selected.row,selected.column));
    const range=selected.rowCount===1&&selected.columnCount===1?(table?.range??currentDataRegion(host.snapshot(),sheet.id,selected.row,selected.column)):selected;
    assertCellRange(range,100000);
    if(range.row+range.rowCount-1>limits.rows||range.column+range.columnCount-1>limits.columns)throw new OfficeError('limit','Selection exceeds the current file format');
    return range;
  }
  function openData(kind:'sort'|'filter'){
    if(host.composing()||state2.find?.open||state2.dataDialog)return;
    if(kind==='sort'&&filterResult)throw new OfficeError('unsupported',t('dataClearFirst'));
    const range=kind==='filter'&&(filterResult||sheet.autoFilter)?(effectiveFilters.get(sheet.id)?.range??sheet.autoFilter!.range):dataRange();
    if(range.rowCount<2)throw new OfficeError('invalid','Select at least two rows including the header');
    state2.dataDialog={kind,sheetId:sheet.id,range,column:state2.column};
    host.render();
  }
  function clearFilter(){
    if(sheet.autoFilter){
      if(host.readOnly)return;
      if(!executeCommand(clearNativeAutoFilter(host.snapshot(),sheet.id)))return;
    }
    state2.filters?.delete(sheet.id);
    host.render();
  }
  function activeTable(){return sheet.tables?.find(t=>contains2(t.range,state2.row,state2.column));}
  function convertTable(){
    const table=activeTable();if(!table)throw new OfficeError('invalid',t('dataTableLabel'));
    if(filterResult)throw new OfficeError('unsupported',t('dataClearFirst'));
    changed(removeDataTable(host.snapshot(),sheet.id,table.id));
  }
  function openAdvancedData(mode:AdvancedDataMode){
    const snap=host.snapshot();if(snap.document.kind!=='sheets')return;
    const checkSource=(area:{sheetId:string;range:CellRange})=>{
      if(state2.calculatedRevision!==snap.revision&&snap.document.kind==='sheets'&&snap.document.sheets.some(s=>Object.values(s.cells).some(c=>c.value.kind==='formula')))throw new OfficeError('unsupported',t('sheetFormulaPending'));
      for(const value of state2.calculation?.values()??[])if(value.spill?.anchor.sheetId===area.sheetId){
        const a=value.spill.anchor,r=area.range;if(a.row<r.row+r.rowCount&&r.row<a.row+value.spill.rows&&a.column<r.column+r.columnCount&&r.column<a.column+value.spill.columns)throw new OfficeError('unsupported',t('formulaSpillReadOnly',{address:cellLabel(a.row,a.column)}));
      }
    };
    const dialog=advancedDataDialog({snapshot:host.snapshot,current:host.isCurrent,t,apply:changed,checkSource},sheet.id,selectionRange(),mode);root2.append(dialog);dialog.showModal();
  }
  for(const mode of Object.keys(advancedDataKeys) as AdvancedDataMode[])toolbar.append(button(advancedDataKeys[mode],'sheet-advanced-'+mode+'-open',()=>openAdvancedData(mode),!!host.readOnly||!!filterResult));
  if(host.rtdToggle){const control=button(host.rtdConnected?'sheetRtdDisconnect':'sheetRtdConnect','sheet-rtd-toggle',()=>host.rtdToggle?.(),!!host.readOnly);control.setAttribute('aria-pressed',String(!!host.rtdConnected));if(host.rtdConnected)control.title=host.rtdConnected;toolbar.append(control);}
  toolbar.append(button('dataRegion','sheet-data-region',()=>{
    const range=dataRange();
    state2.navigate?.(range.row,range.column,range.row+range.rowCount-1,range.column+range.columnCount-1,true);
  },false),button('dataSort','sheet-sort-open',()=>openData('sort'),!!host.readOnly||!!filterResult),
  button('dataFilter','sheet-filter-open',()=>openData('filter'),!!host.readOnly&&!!sheet.autoFilter),
  button('dataClearFilter','sheet-filter-clear',clearFilter,(!filterResult&&!sheet.autoFilter)||!!host.readOnly&&!!sheet.autoFilter),
  button('dataTableCreate','sheet-table-create',()=>changed(createDataTable(host.snapshot(),sheet.id,dataRange())),!nativeMode||!!filterResult),
  button('dataTableConvert','sheet-table-convert',convertTable,!nativeMode||!sheet.tables?.length||!!filterResult));
  const selected = sheet.cells[`${state2.row}:${state2.column}`];
  const currentStyle = ():CellStyle => {
    const cell = sheet.cells[`${state2.row}:${state2.column}`];
    return { ...cell?.styleId ? model.styles[cell.styleId]?.properties : {}, ...cell?.style };
  };
  const selectedStyle = currentStyle();
  for (const [key, property, id] of [["writerBold", "bold", "sheet-bold"], ["writerItalic", "italic", "sheet-italic"], ["writerUnderline", "underline", "sheet-underline"]] as const) {
    const b = button(key, id, () => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { style: { [property]: !currentStyle()[property] } })));
    b.setAttribute("aria-pressed", String(Boolean(selectedStyle[property])));
    toolbar.append(b);
  }
  const family = make("input");
  family.value = selectedStyle.fontFamily ?? model.defaultTextStyle.fontFamily ?? "Arial";
  family.id = "sheet-font";
  family.maxLength = 128;
  family.disabled = Boolean(host.readOnly);
  family.onchange = () => guard(() => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { style: { fontFamily: family.value } })));
  toolbar.append(label("writerFontFamily", family));
  const fontSize = make("input");
  fontSize.type = "number";
  fontSize.min = "1";
  fontSize.max = "409";
  fontSize.step = ".5";
  fontSize.value = String((selectedStyle.fontSize ?? model.defaultTextStyle.fontSize ?? 139700) / 12700);
  fontSize.id = "sheet-font-size";
  fontSize.disabled = Boolean(host.readOnly);
  fontSize.onchange = () => guard(() => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { style: { fontSize: Math.round(Number(fontSize.value) * 12700) } })));
  toolbar.append(label("writerFontSize", fontSize));
  for (const [key, property, id, fallback] of [["writerTextColor", "color", "sheet-text-color", "#222735"], ["sheetFillColor", "fill", "sheet-fill-color", "#ffffff"]] as const) {
    const picker = make("input");
    picker.type = "color";
    picker.id = id;
    picker.value = colorHex(selectedStyle[property], fallback);
    picker.disabled = Boolean(host.readOnly);
    picker.onchange = () => guard(() => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { style: { [property]: rgb(picker.value) } })));
    toolbar.append(label(key, picker));
  }
  for (const [key, value, id] of [["writerAlignLeft", "start", "sheet-align-start"], ["writerAlignCenter", "center", "sheet-align-center"], ["writerAlignRight", "end", "sheet-align-end"]] as const) toolbar.append(button(key, id, () => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { style: { alignment: value } }))));
  toolbar.append(button("sheetWrap", "sheet-wrap", () => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { style: { wrapText: !currentStyle().wrapText } }))));
  toolbar.append(button("sheetBorder", "sheet-border", () => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { style: { border: { width: 9525, color: { kind: "rgba", red: 110, green: 120, blue: 135, alpha: 255 } } } }))));
  const diagonalDialog=make('dialog');diagonalDialog.id='sheet-diagonal-dialog';
  const diagonalHead=make('header');diagonalHead.append(make('h2',t('sheetDiagonalBorder')),button('close','sheet-diagonal-close',()=>diagonalDialog.close(),false));diagonalDialog.append(diagonalHead);
  const direction=make('select');direction.id='sheet-diagonal-direction';
  for(const [value,key,symbol]of [['none','slideListNone','—'],['up','sheetDiagonalUp','╱'],['down','sheetDiagonalDown','╲'],['both','sheetDiagonalBoth','╳']] as const){const o=make('option',symbol+' '+t(key));o.value=value;direction.append(o);}
  const diagonalLine=make('select');diagonalLine.id='sheet-diagonal-line';
  const diagonalPatterns:[CellBorderLine,string][]=[['hair','────────'],['thin','━━━━━━'],['medium','▬▬▬▬▬▬'],['thick','██████'],['dotted','• • • • •'],['dashed','━ ━ ━ ━'],['mediumDashed','▬ ▬ ▬'],['double','══════'],['dashDot','━ • ━ •'],['mediumDashDot','▬ • ▬ •'],['dashDotDot','━ • • ━'],['mediumDashDotDot','▬ • • ▬'],['slantDashDot','╱ • ╱ •']];
  for(const [value,symbol]of diagonalPatterns){const option=make('option',symbol);option.value=value;diagonalLine.append(option);}
  const diagonalColor=make('input');diagonalColor.id='sheet-diagonal-color';diagonalColor.type='color';
  const syncDiagonal=()=>{diagonalLine.disabled=diagonalColor.disabled=direction.value==='none';};
  direction.onchange=syncDiagonal;
  diagonalDialog.append(label('sheetDiagonalDirection',direction),label('slideStrokePattern',diagonalLine),label('writerRuleColor',diagonalColor));
  diagonalDialog.append(button('sheetApply','sheet-diagonal-apply',()=>{
    const selectedDirection=direction.value;
    if(!['none','up','down','both'].includes(selectedDirection))throw new OfficeError('invalid','Invalid diagonal direction');
    const border=selectedDirection==='none'?null:{line:diagonalLine.value as CellBorderLine,color:rgb(diagonalColor.value),...(selectedDirection==='up'||selectedDirection==='both'?{up:true as const}:{}),...(selectedDirection==='down'||selectedDirection==='both'?{down:true as const}:{})};
    const command=setCellDiagonalBorder(host.snapshot(),sheet.id,selectionRange(),border);changed(command);diagonalDialog.close();
  },!!host.readOnly),button('cancel','sheet-diagonal-cancel',()=>diagonalDialog.close(),false));
  root2.append(diagonalDialog);
  const diagonalButton=button('sheetDiagonalBorder','sheet-diagonal-open',()=>{
    const selectedRange=selectionRange(),anchor=sheet.merges.find(m=>contains2(m,state2.row,state2.column));
    const cell=sheet.cells[(anchor?.row??state2.row)+':'+(anchor?.column??state2.column)],edge=cell?.style?.diagonalBorder;
    direction.value=edge?.up?(edge.down?'both':'up'):edge?.down?'down':'none';diagonalLine.value=edge?.line??'thin';diagonalColor.value=colorHex(edge?.color,'#222735');syncDiagonal();
    diagonalDialog.setAttribute('aria-label',t('sheetDiagonalBorder')+' · '+cellLabel(selectedRange.row,selectedRange.column));diagonalDialog.showModal();
  },!!host.readOnly);
  toolbar.append(diagonalButton);
  const namedStyle=make('select');namedStyle.id='sheet-named-style';
  const chooseStyle=make('option','—');chooseStyle.value='';namedStyle.append(chooseStyle);
  for(const name of ['Normal',...(model.namedCellStyles??[]).map(s=>s.name)]){const option=make('option',name);option.value=name;namedStyle.append(option);}
  namedStyle.value=selected?.namedStyle??'Normal';
  namedStyle.disabled=!!host.readOnly||host.format==='xls'||!model.namedCellStyles?.length;
  namedStyle.onchange=()=>guard(()=>{if(namedStyle.value)changed(applyNamedCellStyle(host.snapshot(),sheet.id,selectionRange(),namedStyle.value));});
  if(model.namedCellStyles?.length)toolbar.append(label('ribbonStyles',namedStyle));
  root2.append(toolbar);
  const second = make("div", "", "sheets-formatbar");
  const formats = make("select");
  formats.id = "sheet-number-format";
  formats.disabled = Boolean(host.readOnly);
  const currencyPreset=regionalCurrencyFormat(host.locale());
  for (const [key, value] of [["sheetGeneral", "General"], ["sheetNumber", "0.00"], ["sheetPercent", "0.00%"], ["sheetCurrency", currencyPreset.format], ["sheetDate", "yyyy-mm-dd"], ["sheetTime", "hh:mm:ss"], ["sheetScientific", "0.00E+00"]] as const) {
    const option = make("option", key==="sheetCurrency"?t(key)+" ("+currencyPreset.currency+")":t(key));
    option.value = value;
    formats.append(option);
  }
  if (selected?.numberFormat && !Array.from(formats.options).some((x) => x.value === selected.numberFormat)) {
    const option = make("option", selected.numberFormat);
    option.value = selected.numberFormat;
    formats.append(option);
  }
  formats.value = selected?.numberFormat ?? "General";
  formats.onchange = () => guard(() => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { numberFormat: formats.value })));
  second.append(label("sheetNumberFormat", formats));
  const custom = make("input");
  custom.id = "sheet-custom-format";
  custom.value = selected?.numberFormat ?? "General";
  custom.maxLength = 1024;
  custom.disabled = Boolean(host.readOnly);
  custom.onchange = () => guard(() => changed(formatCells(host.snapshot(), sheet.id, selectionRange(), { numberFormat: custom.value })));
  second.append(label("sheetCustomFormat", custom));
  const mode = make("select");
  mode.id = "sheet-formula-mode";
  for (const [value, key] of [["canonical", "sheetCanonical"], ["regional", "sheetRegional"]] as const) {
    const o = make("option", t(key));
    o.value = value;
    mode.append(o);
  }
  mode.value = state2.inputMode;
  mode.onchange = () => {
    if (!flush()) {
      mode.value = state2.inputMode;
      return;
    }
    state2.inputMode = mode.value === "regional" ? "regional" : "canonical";
    host.render();
  };
  second.append(label("sheetFormulaMode", mode));
  second.append(button("sheetMerge", "sheet-merge", () => changed(mergeCells(host.snapshot(), sheet.id, selectionRange()))), button("sheetUnmerge", "sheet-unmerge", () => changed(unmergeCells(host.snapshot(), sheet.id, selectionRange()))));
  second.append(button("sheetClear", "sheet-clear", () => changed(clearCells(host.snapshot(), sheet.id, selectionRange()))), button("sheetFillDown", "sheet-fill-down", () => changed(fillCells(host.snapshot(), sheet.id, selectionRange(), "down"))), button("sheetFillRight", "sheet-fill-right", () => changed(fillCells(host.snapshot(), sheet.id, selectionRange(), "right"))));
  const sameCopy=()=>!!copied&&copied.documentId===model.documentId&&copied.contentId===host.snapshot().contentId;
  const pasteSpecial=button('sheetPasteSpecial','sheet-paste-special',()=>{
    if(!sameCopy()||filterResult)throw new OfficeError('unsupported',t('sheetPasteCopyFirst'));
    const source={...copied!},destination={row:state2.row,column:state2.column},revision=host.snapshot().revision;
    assertCellRange({...source.range,...destination});if(destination.row+source.range.rowCount-1>limits.rows||destination.column+source.range.columnCount-1>limits.columns)throw new OfficeError('limit','Paste exceeds native format dimensions');
    const dialog=make('dialog');dialog.id='sheet-paste-special-dialog';
    const mode=make('select');mode.id='sheet-paste-special-mode';mode.setAttribute('aria-label',t('sheetPasteSpecial'));
    for(const [value,key] of [['values','sheetPasteValues'],['formats','sheetPasteFormats']] as const){const option=make('option',t(key));option.value=value;mode.append(option);}
    const sourceName=model.sheets.find(s=>s.id===source.sheetId)?.name??'';
    const sourceLabel=sourceName+' · '+cellLabel(source.range.row,source.range.column)+':'+cellLabel(source.range.row+source.range.rowCount-1,source.range.column+source.range.columnCount-1);
    dialog.append(make('h2',t('sheetPasteSpecial')),make('p',sourceLabel),make('p',t('sheetPasteSpecialNote'),'muted'),label('sheetPasteSpecial',mode));
    dialog.append(button('cancel','sheet-paste-special-cancel',()=>dialog.close(),false),button('dataApply','sheet-paste-special-apply',()=>{
      if(!host.isCurrent()||host.snapshot().revision!==revision||!sameCopy())throw new OfficeError('conflict','Copied range changed');
      const calculation={revision:state2.calculatedRevision??-1,get:(sid:string,r:number,c:number)=>state2.calculation?.get(calculationKey(sid,r,c))??{state:'stale' as const}};
      if(changed(pasteCellsSpecial(host.snapshot(),source.sheetId,source.range,sheet.id,destination.row,destination.column,mode.value as 'values'|'formats',calculation)))dialog.close();
    }));
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();
  },!!host.readOnly||!sameCopy()||!!filterResult);
  const fillSeries=button('sheetFillSeries','sheet-fill-series',()=>{
    const range=selectionRange(),revision=host.snapshot().revision,dialog=make('dialog');dialog.id='sheet-fill-series-dialog';
    const step=make('input');step.type='number';step.step='any';step.value='1';step.id='sheet-series-step';
    dialog.append(make('h2',t('sheetFillSeries')),make('p',t('sheetSeriesNote'),'muted'),label('sheetSeriesStep',step),button('cancel','sheet-series-cancel',()=>dialog.close(),false),button('dataApply','sheet-series-apply',()=>{
      if(!host.isCurrent()||host.snapshot().revision!==revision)throw new OfficeError('conflict','Selection changed');
      if(changed(fillNumericSeries(host.snapshot(),sheet.id,range,step.valueAsNumber)))dialog.close();
    }));
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();step.focus();
  },!!host.readOnly||!!filterResult);
  second.append(pasteSpecial,fillSeries);
  const autoSum=button('sheetAutoSum','sheet-autosum',()=>{
    if(!root2.isConnected||!host.isCurrent())return;
    if(filterResult)throw new OfficeError('unsupported',t('dataClearFirst'));
    const range=selectionRange();
    if(range.rowCount!==1||range.columnCount!==1)throw new OfficeError('invalid',t('sheetAutoSumNote'));
    const suggestion=suggestAutoSum(host.snapshot(),sheet.id,state2.row,state2.column);
    // Enter the ordinary formula editor; Esc discards the suggestion and
    // Enter commits the same validated cell transaction as typed formulas.
    const text=state2.inputMode==='regional'?localizeFormula(suggestion.source,host.locale()):suggestion.source;
    beginEdit(text);suggestedSum=suggestion.range;formula.value=text;paint();
  },!!host.readOnly||!!filterResult);
  autoSum.setAttribute('aria-keyshortcuts','Alt+=');second.append(autoSum);
  root2.append(second);
  const conditionalDialog=make('dialog');conditionalDialog.id='sheet-conditional-dialog';conditionalDialog.className='sheet-validation-dialog';
  const conditionalTitle=make('header');conditionalTitle.append(make('h2',t('sheetConditionalRules')),button('close','sheet-conditional-close',()=>conditionalDialog.close(),false));conditionalDialog.append(conditionalTitle);
  const sortedRules=[...(sheet.conditionalRules??[])].sort((a,b)=>a.priority-b.priority);
  const cfKinds={cellIs:'sheetConditionalCell',colorScale:'sheetConditionalScale',dataBar:'sheetConditionalBar',iconSet:'sheetConditionalIcons',duplicateValues:'sheetConditionalDuplicate',uniqueValues:'sheetConditionalUnique',top10:'sheetConditionalRank',expression:'sheetConditionalFormula'} as const;
  const rangeText=(ranges:readonly CellRange[])=>ranges.map(r=>cellLabel(r.row,r.column)+':'+cellLabel(r.row+r.rowCount-1,r.column+r.columnCount-1)).join(', ');
  const ruleList=make('select');ruleList.id='sheet-conditional-rules';ruleList.size=4;
  for(const rule of sortedRules){const option=make('option',rule.priority+' · '+t(cfKinds[rule.type??'cellIs'])+' · '+rangeText(rule.ranges));option.value=String(rule.priority);ruleList.append(option);}
  let editingPriority:number|undefined,ruleRanges:CellRange[]=[];
  const ruleRange=make('span');ruleRange.id='sheet-conditional-range';
  const type=make('select');type.id='sheet-conditional-type';
  for(const [v,key]of Object.entries(cfKinds)){const o=make('option',t(key));o.value=v;type.append(o);}
  const op=make('select');op.id='sheet-conditional-operator';
  for(const [value,symbol]of [['greaterThan','>'],['greaterThanOrEqual','≥'],['lessThan','<'],['lessThanOrEqual','≤'],['equal','='],['notEqual','≠'],['between','…'],['notBetween','¬ …']] as const){const option=make('option',symbol);option.value=value;op.append(option);}
  const numberInput=(id:string,value:string,min?:number,max?:number)=>{const n=make('input');n.type='number';n.step='any';n.id='sheet-conditional-'+id;n.value=value;if(min!==undefined)n.min=String(min);if(max!==undefined)n.max=String(max);return n;};
  const threshold=numberInput('value','0'),upper=numberInput('upper','0'),rank=numberInput('rank','10',1,1000);
  const check=(id:string)=>{const n=make('input');n.type='checkbox';n.id='sheet-conditional-'+id;return n;};
  const stop=check('stop'),rankBottom=check('bottom'),percent=check('percent'),showValue=check('show-value'),reverse=check('reverse');
  const formulaInput=make('input');formulaInput.id='sheet-conditional-formula';formulaInput.maxLength=8192;formulaInput.spellcheck=false;
  const highlight=make('input');highlight.type='color';highlight.value='#ffdca0';highlight.id='sheet-conditional-color';
  const iconSet=make('select');iconSet.id='sheet-conditional-icon-set';
  for(const id of CONDITIONAL_ICON_SETS){const o=make('option',id);o.value=id;iconSet.append(o);}
  const stopsCount=make('select');stopsCount.id='sheet-conditional-stops-count';for(const n of [2,3]){const o=make('option',String(n));o.value=String(n);stopsCount.append(o);}
  const minLength=numberInput('min-length','10',0,100),maxLength=numberInput('max-length','90',0,100);
  const stops=make('div','','sheet-cf-stops');stops.id='sheet-conditional-stops';
  let stopFields:{kind:HTMLSelectElement;value:HTMLInputElement;color:HTMLInputElement;inclusive:HTMLInputElement}[]=[];
  const opLabel=label('sheetConditionalOperator',op),thresholdLabel=label('sheetConditionalValue',threshold),upperLabel=label('sheetConditionalUpper',upper),fillLabel=label('sheetFillColor',highlight),stopLabel=label('sheetConditionalStop',stop),rankLabel=label('sheetConditionalRank',rank),bottomLabel=label('sheetConditionalBottom',rankBottom),percentLabel=label('sheetConditionalPercent',percent),formulaLabel=label('sheetConditionalFormula',formulaInput),setLabel=label('sheetConditionalIcons',iconSet),countLabel=label('sheetConditionalStops',stopsCount),showLabel=label('sheetConditionalShowValue',showValue),reverseLabel=label('sheetConditionalReverse',reverse),minLabel=label('sheetConditionalMinLength',minLength),maxLabel=label('sheetConditionalMaxLength',maxLength);
  const advanced=(kind:string)=>['colorScale','dataBar','iconSet'].includes(kind);
  function buildStops(existing?:readonly DeepReadonly<ConditionalThreshold>[],colors?:readonly Color[]){
    stops.replaceChildren();stopFields=[];
    const count=type.value==='colorScale'?Number(stopsCount.value):type.value==='iconSet'?Number(iconSet.value[0]):2;
    if(!advanced(type.value))return;
    for(let i=0;i<count;i++){
      const row=make('div','','sheet-cf-stop-row'),kind=make('select');kind.id='sheet-conditional-stop-type-'+i;
      const keys={min:'sheetConditionalMin',max:'sheetConditionalMax',num:'sheetConditionalValue',percent:'sheetConditionalPercent',percentile:'sheetConditionalPercentile'} as const;
      for(const [value,key]of Object.entries(keys)){if(value==='min'&&i!==0||value==='max'&&i!==count-1)continue;const o=make('option',t(key));o.value=value;kind.append(o);}
      const value=numberInput('stop-value-'+i,String(Math.floor(i*100/count))),color=make('input'),inclusive=check('inclusive-'+i);color.type='color';color.id='sheet-conditional-stop-color-'+i;
      const preset=type.value==='iconSet'?'percent':i===0?'min':i===count-1?'max':'percentile';
      kind.value=existing?.[i]?.type??preset;value.value=String(existing?.[i]?.value??(type.value==='iconSet'?Math.floor(i*100/count):50));
      color.value=colors?.[i]?colorHex(colors[i],'#ffffff'):i===0?'#f8696b':i===count-1?'#63be7b':'#ffeb84';
      inclusive.checked=existing?.[i]?.inclusive!==false;
      kind.setAttribute('aria-label',t('sheetConditionalStops')+' '+(i+1));value.setAttribute('aria-label',t('sheetConditionalValue')+' '+(i+1));color.setAttribute('aria-label',t('sheetFillColor')+' '+(i+1));inclusive.setAttribute('aria-label','≥');
      const change=()=>{value.disabled=kind.value==='min'||kind.value==='max';};kind.onchange=change;change();
      row.append(make('span',String(i+1)),kind,value);if(type.value==='colorScale')row.append(color);if(type.value==='iconSet')row.append(label('sheetConditionalInclusive',inclusive));stops.append(row);stopFields.push({kind,value,color,inclusive});
    }
  }
  function refresh(){
    const k=type.value,visual=advanced(k);
    opLabel.hidden=k!=='cellIs';thresholdLabel.hidden=k!=='cellIs';upperLabel.hidden=k!=='cellIs'||!['between','notBetween'].includes(op.value);
    fillLabel.hidden=k==='colorScale'||k==='iconSet';stopLabel.hidden=visual;rankLabel.hidden=k!=='top10';bottomLabel.hidden=k!=='top10';percentLabel.hidden=k!=='top10';
    formulaLabel.hidden=k!=='expression';setLabel.hidden=k!=='iconSet';countLabel.hidden=k!=='colorScale';showLabel.hidden=k!=='dataBar'&&k!=='iconSet';reverseLabel.hidden=k!=='iconSet';minLabel.hidden=maxLabel.hidden=k!=='dataBar';stops.hidden=!visual;
  }
  type.onchange=()=>{refresh();buildStops();};op.onchange=refresh;stopsCount.onchange=()=>buildStops();iconSet.onchange=()=>buildStops();
  const ruleDelete=button('sheetConditionalRemove','sheet-conditional-remove',()=>{if(editingPriority!==undefined&&changed(removeConditionalRule(host.snapshot(),sheet.id,editingPriority)))conditionalDialog.close();},true);
  const moveUp=button('sheetConditionalUp','sheet-conditional-up',()=>{if(editingPriority!==undefined&&changed(moveConditionalRule(host.snapshot(),sheet.id,editingPriority,-1)))conditionalDialog.close();},true);
  const moveDown=button('sheetConditionalDown','sheet-conditional-down',()=>{if(editingPriority!==undefined&&changed(moveConditionalRule(host.snapshot(),sheet.id,editingPriority,1)))conditionalDialog.close();},true);
  const reset=()=>{
    editingPriority=undefined;ruleList.selectedIndex=-1;ruleRanges=[selectionRange()];ruleRange.textContent=rangeText(ruleRanges);type.value='cellIs';op.value='greaterThan';threshold.value=upper.value='0';rank.value='10';formulaInput.value='';highlight.value='#ffdca0';
    stop.checked=rankBottom.checked=percent.checked=reverse.checked=false;showValue.checked=true;iconSet.value='3TrafficLights1';stopsCount.value='3';minLength.value='10';maxLength.value='90';
    ruleDelete.disabled=moveUp.disabled=moveDown.disabled=true;refresh();buildStops();
  };
  function load(priority:number){
    const at=sortedRules.findIndex(r=>r.priority===priority),r=sortedRules[at];if(!r)return;
    reset();editingPriority=priority;ruleList.value=String(priority);ruleRanges=r.ranges.map(v=>({...v}));ruleRange.textContent=rangeText(ruleRanges);type.value=r.type??'cellIs';stop.checked=!!r.stopIfTrue;
    if('style'in r&&r.style.fill)highlight.value=colorHex(r.style.fill,'#ffdca0');
    if(r.type===undefined||r.type==='cellIs'){op.value=r.operator;threshold.value=String(r.values[0]);upper.value=String(r.values[1]??0);}
    else if(r.type==='expression')formulaInput.value=r.formula;
    else if(r.type==='top10'){rank.value=String(r.rank);rankBottom.checked=r.bottom;percent.checked=r.percent;}
    else if(r.type==='colorScale')stopsCount.value=String(r.thresholds.length);
    else if(r.type==='dataBar'){highlight.value=colorHex(r.color,'#63be7b');minLength.value=String(r.minLength);maxLength.value=String(r.maxLength);showValue.checked=r.showValue;}
    else if(r.type==='iconSet'){iconSet.value=r.iconSet;reverse.checked=r.reverse;showValue.checked=r.showValue;}
    refresh();buildStops('thresholds'in r?r.thresholds:undefined,r.type==='colorScale'?r.colors:undefined);
    ruleDelete.disabled=!!host.readOnly;moveUp.disabled=!!host.readOnly||at===0;moveDown.disabled=!!host.readOnly||at===sortedRules.length-1;
  }
  ruleList.onchange=()=>load(Number(ruleList.value));
  const readStops=():ConditionalThreshold[]=>stopFields.map(f=>({type:f.kind.value as ConditionalThreshold['type'],...!f.value.disabled?{value:f.value.valueAsNumber}:{},...type.value==='iconSet'&&!f.inclusive.checked?{inclusive:false}:{}}));
  const addRule=button('dataApply','sheet-conditional-add',()=>{
    const k=type.value,previous=sortedRules.find(r=>r.priority===editingPriority),base={ranges:ruleRanges,...!advanced(k)&&stop.checked?{stopIfTrue:true}:{}};
    const previousStyle=previous&&'style'in previous?previous.style:undefined;
    const style={...previousStyle,...(!previousStyle||previousStyle.fill||highlight.value!=='#ffdca0'?{fill:rgb(highlight.value)}:{})};
    let rule:ConditionalRuleInput;
    if(k==='cellIs')rule={...base,operator:op.value as ConditionalOperator,values:upperLabel.hidden?[threshold.valueAsNumber]:[threshold.valueAsNumber,upper.valueAsNumber],style};
    else if(k==='expression')rule={...base,type:k,formula:formulaInput.value.startsWith('=')?formulaInput.value:'='+formulaInput.value,style};
    else if(k==='duplicateValues'||k==='uniqueValues')rule={...base,type:k,style};
    else if(k==='top10')rule={...base,type:k,rank:rank.valueAsNumber,bottom:rankBottom.checked,percent:percent.checked,style};
    else if(k==='colorScale')rule={...base,type:k,thresholds:readStops(),colors:stopFields.map(f=>rgb(f.color.value))};
    else if(k==='dataBar')rule={...base,type:k,thresholds:readStops(),color:rgb(highlight.value),minLength:minLength.valueAsNumber,maxLength:maxLength.valueAsNumber,showValue:showValue.checked};
    else rule={...base,type:'iconSet',thresholds:readStops(),iconSet:iconSet.value as ConditionalIconSet,reverse:reverse.checked,showValue:showValue.checked};
    const current=host.snapshot();if(current.revision!==snapshot.revision)throw new OfficeError('conflict','Workbook changed');
    if(changed(editingPriority===undefined?addConditionalRule(current,sheet.id,rule):replaceConditionalRule(current,sheet.id,editingPriority,rule)))conditionalDialog.close();
  },!!host.readOnly||host.format==='xls');
  const newRule=button('sheetNameNew','sheet-conditional-new',reset,!!host.readOnly||host.format==='xls');
  const ruleActions=make('div','','sheet-audit-actions');ruleActions.append(newRule,ruleDelete,moveUp,moveDown);
  conditionalDialog.append(label('sheetConditionalRules',ruleList),ruleActions,label('sheetAddress',ruleRange),label('sheetValidationType',type),opLabel,thresholdLabel,upperLabel,rankLabel,bottomLabel,percentLabel,formulaLabel,fillLabel,countLabel,setLabel,stops,minLabel,maxLabel,showLabel,reverseLabel,stopLabel,addRule);
  root2.append(conditionalDialog);
  const chartKinds={column:'sheetChartColumn',line:'sheetChartLine',pie:'sheetChartPie',bar:'sheetChartBar',area:'sheetChartArea',doughnut:'sheetChartDoughnut',scatter:'sheetChartScatter',combo:'sheetChartCombo'} as const;
  const chartPalette=['#4679bc','#df8844','#60a276','#a56bb0','#d4aa38','#4c9da7','#bb6064','#71859c'];
  const chartDialog=make('dialog');chartDialog.id='sheet-chart-dialog';chartDialog.className='sheet-validation-dialog sheet-chart-manager';
  const chartHead=make('header');chartHead.append(make('h2',t('sheetCharts')),button('close','sheet-chart-close',()=>chartDialog.close(),false));chartDialog.append(chartHead);
  const chartList=make('select');chartList.id='sheet-chart-list';chartList.size=3;
  const chartType=make('select');chartType.id='sheet-chart-type';
  for(const [value,key]of Object.entries(chartKinds)){const o=make('option',t(key));o.value=value;chartType.append(o);}
  for(const [i,chart]of (sheet.charts??[]).entries()){const o=make('option',(i+1)+' · '+(chart.title??t(chartKinds[chart.kind]))+' · '+cellLabel(chart.anchor.row,chart.anchor.column));o.value=String(i);chartList.append(o);}
  const textInput=(id:string,max=255)=>{const e=make('input');e.id='sheet-chart-'+id;e.maxLength=max;return e;};
  const numericInput=(id:string)=>{const e=textInput(id);e.type='number';e.step='any';return e;};
  const chartCheck=(id:string)=>{const e=make('input');e.type='checkbox';e.id='sheet-chart-'+id;return e;};
  const titleInput=textInput('title'),legend=make('select'),labels=chartCheck('labels'),secondary=chartCheck('secondary'),comboCount=numericInput('combo-count'),hole=numericInput('hole-size');
  legend.id='sheet-chart-legend';for(const [value,key]of [['right','sheetChartRight'],['left','sheetChartLeft'],['top','sheetChartTop'],['bottom','sheetChartBottom'],['none','sheetPivotNone']] as const){const o=make('option',t(key));o.value=value;legend.append(o);}
  comboCount.min='1';comboCount.max='15';comboCount.step='1';hole.min='10';hole.max='90';hole.step='1';
  const anchorInput=textInput('anchor',12),widthInput=numericInput('width'),heightInput=numericInput('height');
  widthInput.min=heightInput.min='1';widthInput.max=heightInput.max='5249';
  const axisFields=(prefix:string,key:MessageKey)=>{
    const title=textInput(prefix+'-title'),min=numericInput(prefix+'-min'),max=numericInput(prefix+'-max'),unit=numericInput(prefix+'-unit');
    const group=make('fieldset');group.className='sheet-chart-axis';group.append(make('legend',t(key)),label('sheetChartTitle',title));
    const numeric=make('div');numeric.append(label('sheetConditionalMin',min),label('sheetConditionalMax',max),label('sheetChartMajorUnit',unit));group.append(numeric);
    return {title,min,max,unit,group,numeric};
  };
  const xFields=axisFields('x','sheetChartCategoryAxis'),yFields=axisFields('y','sheetChartValueAxis'),sFields=axisFields('secondary','sheetChartSecondaryAxis');
  const secondaryLabel=label('sheetChartSecondaryAxis',secondary),comboLabel=label('sheetChartComboColumns',comboCount),holeLabel=label('sheetChartHole',hole);
  const colorGroup=make('fieldset');colorGroup.className='sheet-chart-axis';colorGroup.append(make('legend',t('sheetChartSeriesColors')));
  const colorFields=make('div','','sheet-chart-color-fields');colorFields.id='sheet-chart-color-fields';colorGroup.append(colorFields);
  const sourceNote=make('p',t('sheetChartSourceNote'),'muted');
  let editIndex:number|undefined,selectedRange:CellRange=selectionRange(),colors:HTMLInputElement[]=[];
  const isCircular=()=>chartType.value==='pie'||chartType.value==='doughnut';
  const count=()=>editIndex===undefined?Math.max(0,Math.min(16,selectedRange.columnCount-1)):sheet.charts?.[editIndex]?.series.length??0;
  function buildColors(old?:DeepReadonly<SheetChart>){
    colors=[];colorFields.replaceChildren();
    for(let i=0;i<count();i++){
      const picker=make('input');picker.type='color';picker.id='sheet-chart-series-color-'+i;picker.value=old?.series[i]?.color?'#'+old.series[i]!.color:chartPalette[i%chartPalette.length]!;
      picker.dataset.explicit=old?.series[i]?.color?'1':'0';picker.oninput=()=>{picker.dataset.explicit='1';};picker.onchange=()=>{picker.dataset.explicit='1';};
      const wrapper=make('label');wrapper.append(make('span',String(i+1)),picker);picker.setAttribute('aria-label',t('sheetChartSeriesColors')+' '+(i+1));colorFields.append(wrapper);colors.push(picker);
    }
  }
  function refreshChartControls(){
    const circular=isCircular(),combo=chartType.value==='combo';
    xFields.group.hidden=yFields.group.hidden=circular;xFields.numeric.hidden=chartType.value!=='scatter';
    secondaryLabel.hidden=comboLabel.hidden=!combo;sFields.group.hidden=!combo||!secondary.checked;
    holeLabel.hidden=chartType.value!=='doughnut';colorGroup.hidden=circular;
  }
  chartType.onchange=refreshChartControls;secondary.onchange=refreshChartControls;
  const setAxis=(fields:ReturnType<typeof axisFields>,a?:DeepReadonly<SheetChartAxis>)=>{fields.title.value=a?.title??'';fields.min.value=a?.minimum!==undefined?String(a.minimum):'';fields.max.value=a?.maximum!==undefined?String(a.maximum):'';fields.unit.value=a?.majorUnit!==undefined?String(a.majorUnit):'';};
  const readAxis=(fields:ReturnType<typeof axisFields>,numeric:boolean):SheetChartAxis|undefined=>{
    const a:SheetChartAxis={...(fields.title.value.trim()?{title:fields.title.value.trim()}:{}),...(numeric&&fields.min.value!==''?{minimum:fields.min.valueAsNumber}:{}),...(numeric&&fields.max.value!==''?{maximum:fields.max.valueAsNumber}:{}),...(numeric&&fields.unit.value!==''?{majorUnit:fields.unit.valueAsNumber}:{})};
    return Object.keys(a).length?a:undefined;
  };
  function chartOptions():SheetChartOptions{
    const x=!isCircular()?readAxis(xFields,chartType.value==='scatter'):undefined,y=!isCircular()?readAxis(yFields,true):undefined;
    return {...titleInput.value.trim()?{title:titleInput.value.trim()}:{},...legend.value!=='right'?{legend:legend.value as NonNullable<SheetChart['legend']>}:{},...labels.checked?{dataLabels:true}:{},...x?{xAxis:x}:{},...y?{yAxis:y}:{},...chartType.value==='combo'?{comboColumnCount:comboCount.valueAsNumber,...secondary.checked?{secondaryAxis:readAxis(sFields,true)??{}}:{}}:{},...chartType.value==='doughnut'&&hole.valueAsNumber!==50?{holeSize:hole.valueAsNumber}:{}};
  }
  function chartAnchor():Partial<SheetChart['anchor']>{
    const out:Partial<SheetChart['anchor']>={};
    if(anchorInput.value.trim()){
      const m=/^([A-Za-z]{1,3})([1-9]\d*)$/.exec(anchorInput.value.trim());if(!m)throw new OfficeError('invalid',t('sheetInputInvalid'));
      out.row=Number(m[2]);out.column=[...m[1]!.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);out.offsetX=0;out.offsetY=0;
    }
    if(widthInput.value!=='')out.width=Math.round(widthInput.valueAsNumber*9525);if(heightInput.value!=='')out.height=Math.round(heightInput.valueAsNumber*9525);
    return out;
  }
  const selectedColors=()=>isCircular()?[]:colors.map(c=>c.dataset.explicit==='1'?c.value.slice(1).toUpperCase():undefined);
  const remove=button('sheetChartRemove','sheet-chart-remove',()=>{if(editIndex!==undefined&&changed(removeSheetChart(host.snapshot(),sheet.id,editIndex)))chartDialog.close();},true);
  const change=button('dataApply','sheet-chart-change-kind',()=>{
    if(editIndex===undefined)return;
    const current=host.snapshot();if(current.revision!==snapshot.revision)throw new OfficeError('conflict','Workbook changed');
    const original=sheet.charts![editIndex]!,color=selectedColors(),anchor=chartAnchor();
    // Preserve sub-cell offsets when the user has not moved the anchor.
    if(anchor.row===original.anchor.row&&anchor.column===original.anchor.column){delete anchor.offsetX;delete anchor.offsetY;}
    const chart:SheetChart={kind:chartType.value as SheetChart['kind'],categories:{...original.categories},series:original.series.map((s,i)=>({values:{...s.values},...s.label?{label:{...s.label}}:{},...color[i]?{color:color[i]}:{}})),anchor:{...original.anchor,...anchor},...chartOptions()};
    if(changed(updateSheetChart(current,sheet.id,editIndex,chart)))chartDialog.close();
  },true);
  const addChart=button('sheetChartAdd','sheet-chart-add',()=>{
    if(changed(addSheetChart(host.snapshot(),sheet.id,selectedRange,chartType.value as SheetChart['kind'],chartOptions(),{anchor:chartAnchor(),colors:selectedColors()})))chartDialog.close();
  },!!host.readOnly||host.format==='xls');
  const resetChart=()=>{
    editIndex=undefined;chartList.selectedIndex=-1;selectedRange=selectionRange();chartType.value='column';titleInput.value='';legend.value='right';labels.checked=secondary.checked=false;comboCount.value='1';hole.value='50';
    setAxis(xFields);setAxis(yFields);setAxis(sFields);anchorInput.value='';widthInput.value='';heightInput.value='';remove.disabled=change.disabled=true;addChart.disabled=!!host.readOnly||host.format==='xls';buildColors();refreshChartControls();
  };
  function loadChart(index:number){
    const old=sheet.charts?.[index];if(!old)return;
    editIndex=index;chartList.value=String(index);chartType.value=old.kind;titleInput.value=old.title??'';legend.value=old.legend??'right';labels.checked=!!old.dataLabels;secondary.checked=!!old.secondaryAxis;comboCount.value=String(old.comboColumnCount??1);hole.value=String(old.holeSize??50);
    setAxis(xFields,old.xAxis);setAxis(yFields,old.yAxis);setAxis(sFields,old.secondaryAxis);
    anchorInput.value=cellLabel(old.anchor.row,old.anchor.column);widthInput.value=String(old.anchor.width/9525);heightInput.value=String(old.anchor.height/9525);
    remove.disabled=change.disabled=!!host.readOnly||host.format==='xls';addChart.disabled=true;buildColors(old);refreshChartControls();
  }
  chartList.onchange=()=>loadChart(Number(chartList.value));
  const actions=make('div','','sheet-audit-actions');actions.append(button('sheetNameNew','sheet-chart-new',resetChart,!!host.readOnly||host.format==='xls'),remove,change,addChart);
  chartDialog.append(label('sheetCharts',chartList),sourceNote,label('sheetCharts',chartType),label('sheetChartTitle',titleInput),label('sheetChartLegend',legend),label('sheetChartDataLabels',labels),comboLabel,secondaryLabel,holeLabel,xFields.group,yFields.group,sFields.group,colorGroup,label('sheetAddress',anchorInput),label('sheetChartWidth',widthInput),label('sheetChartHeight',heightInput),actions);
  root2.append(chartDialog);
  toolbar.append(button('sheetCharts','sheet-chart-open',()=>{resetChart();chartDialog.showModal();},!!host.readOnly||host.format==='xls'));
  toolbar.append(button('sheetConditionalRules','sheet-conditional-open',()=>{reset();conditionalDialog.showModal();},!!host.readOnly||host.format==='xls'));
  const controls2 = make("details", "", "sheets-advanced");
  controls2.append(make("summary", t("sheetManage")));
  const management = make("div", "", "sheets-formatbar");
  management.append(button('sheetPrintSetup','sheet-print-open',()=>{
   const dialog=sheetsPrintDialog({snapshot:host.snapshot,current:host.isCurrent,t,apply:changed},sheet.id,selectionRange());root2.append(dialog);dialog.showModal();
  },!!host.readOnly||host.format==='xls'||!!sheet.protection));

  const hiddenFormulas=hasHiddenFormulas(model);
  if(hiddenFormulas){state2.find=undefined;delete state2.auditTrace;}
  function openCellProtection(){
    const before=host.snapshot(),dialog=make('dialog');dialog.id='sheet-cell-protection-dialog';dialog.className='sheet-validation-dialog';
    const locked=make('input'),hidden=make('input');locked.type=hidden.type='checkbox';locked.id='sheet-protection-locked';hidden.id='sheet-protection-hidden';
    const active=sheet.cells[state2.row+':'+state2.column]?.protection;locked.checked=active?.locked!==false;hidden.checked=active?.hidden===true;
    const range=selectionRange(),heading=make('h2',t('sheetCellProtection'));
    const apply=button('dataApply','sheet-cell-protection-apply',()=>{if(changed(setCellProtection(before,sheet.id,range,locked.checked,hidden.checked)))dialog.close();},false);
    const actions=make('div','','sheet-audit-actions');actions.append(button('cancel','sheet-cell-protection-close',()=>dialog.close(),false),apply);
    dialog.append(heading,label('sheetProtectionLocked',locked),label('sheetProtectionHidden',hidden),make('p',t('sheetProtectionNote'),'muted'),actions);
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();
  }
  function openProtection(scope:'sheet'|'workbook'){
    const before=host.snapshot(),protectedNow=scope==='sheet'?!!sheet.protection:!!model.protection;
    const dialog=make('dialog');dialog.id='sheet-protection-dialog';dialog.className='sheet-validation-dialog';
    const heading=make('h2',t(scope==='sheet'?(protectedNow?'sheetUnprotect':'sheetProtect'):(protectedNow?'sheetWorkbookUnprotect':'sheetWorkbookProtect')));
    const pass=make('input');pass.id='sheet-protection-password';pass.type='password';pass.maxLength=15;pass.autocomplete='off';
    const confirm=make('input');confirm.id='sheet-protection-confirm';confirm.type='password';confirm.maxLength=15;confirm.autocomplete='off';
    const ranges:SheetEditRange[]=[],list=make('select');list.id='sheet-protection-ranges';list.size=4;
    const rangeName=make('input');rangeName.id='sheet-protection-range-name';rangeName.maxLength=255;rangeName.value='Range1';
    const rangeInput=make('input');rangeInput.id='sheet-protection-range';rangeInput.value=rangeAddress();
    const textRange=(r:CellRange)=>cellLabel(r.row,r.column)+':'+cellLabel(r.row+r.rowCount-1,r.column+r.columnCount-1);
    const refresh=()=>{list.replaceChildren();for(const [i,r]of ranges.entries()){const o=make('option',r.name+' · '+textRange(r.range));o.value=String(i);list.append(o);}};
    const addRange=()=>{
      const m=/^\$?([A-Za-z]{1,3})\$?([1-9]\d*)(?::\$?([A-Za-z]{1,3})\$?([1-9]\d*))?$/.exec(rangeInput.value.trim());
      if(!m||!rangeName.value.trim())throw new OfficeError('invalid',t('sheetInputInvalid'));
      const col=(s:string)=>[...s.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0),r=Number(m[2]),c=col(m[1]!),rr=Number(m[4]??m[2]),cc=col(m[3]??m[1]!);
      const range={row:r,column:c,rowCount:rr-r+1,columnCount:cc-c+1};assertCellRange(range);
      if(ranges.some(x=>x.name.toUpperCase()===rangeName.value.trim().toUpperCase())||ranges.length>=128)throw new OfficeError('invalid',t('sheetInputInvalid'));
      ranges.push({name:rangeName.value.trim(),range});refresh();rangeName.value='Range'+(ranges.length+1);
    };
    dialog.append(heading,make('p',t('sheetProtectionNote'),'muted'),label('sheetProtectionPassword',pass));
    if(!protectedNow){
      dialog.append(label('sheetProtectionConfirm',confirm));
      if(scope==='sheet'){
        const group=make('fieldset');group.append(make('legend',t('sheetProtectionRanges')),label('sheetProtectionRanges',list),label('sheetNameIdentifier',rangeName),label('sheetAddress',rangeInput),button('sheetNameNew','sheet-protection-range-add',addRange,false),button('sheetNameDelete','sheet-protection-range-remove',()=>{if(list.selectedIndex>=0){ranges.splice(list.selectedIndex,1);refresh();}},false));dialog.append(group);
      }
    }
    const apply=button('dataApply','sheet-protection-apply',()=>{
      if(host.snapshot().revision!==before.revision||!host.isCurrent())throw new OfficeError('conflict','Workbook changed');
      if(!protectedNow&&pass.value!==confirm.value)throw new OfficeError('invalid',t('sheetProtectionMismatch'));
      const cmd=protectedNow?unprotect(before,scope==='sheet'?{kind:'sheet',sheetId:sheet.id}:{kind:'workbook'},pass.value):scope==='sheet'?protectWorksheet(before,sheet.id,pass.value,ranges):protectWorkbook(before,pass.value);
      if(changed(cmd)){pass.value=confirm.value='';dialog.close();}
    },false);
    const actions=make('div','','sheet-audit-actions');actions.append(button('cancel','sheet-protection-close',()=>dialog.close(),false),apply);
    dialog.append(actions);dialog.addEventListener('close',()=>{pass.value=confirm.value='';dialog.remove();},{once:true});root2.append(dialog);dialog.showModal();pass.focus();
  }
  management.append(button('sheetCellProtection','sheet-cell-protection',openCellProtection,!!host.readOnly||!!sheet.protection||host.format==='xls'),
    button(sheet.protection?'sheetUnprotect':'sheetProtect','sheet-protect',()=>openProtection('sheet'),!!host.readOnly||host.format==='xls'),
    button(model.protection?'sheetWorkbookUnprotect':'sheetWorkbookProtect','sheet-workbook-protect',()=>openProtection('workbook'),!!host.readOnly||host.format==='xls'));

  const sheetName = make("input");
  sheetName.id = "sheet-name";
  sheetName.value = sheet.name;
  sheetName.maxLength = 31;
  sheetName.disabled = Boolean(host.readOnly);
  management.append(label("sheetName", sheetName));
  management.append(button("sheetRename", "sheet-rename", () => changed(renameSheet(host.snapshot(), sheet.id, sheetName.value))), button("sheetDelete", "sheet-delete", () => {
    if(filterResult)throw new OfficeError("unsupported",t("dataClearFirst"));
    state2.row = state2.anchorRow = state2.column = state2.anchorColumn = 1;
    changed(deleteSheet(host.snapshot(), sheet.id));
  }), button("sheetMoveLeft", "sheet-move-left", () => changed(moveSheet(host.snapshot(), sheet.id, Math.max(0, model.sheets.findIndex((s) => s.id === sheet.id) - 1)))), button("sheetMoveRight", "sheet-move-right", () => changed(moveSheet(host.snapshot(), sheet.id, Math.min(model.sheets.length - 1, model.sheets.findIndex((s) => s.id === sheet.id) + 1)))));
  management.append(button('sheetDuplicate','sheet-duplicate',()=>{
    if(filterResult)throw new OfficeError('unsupported',t('dataClearFirst'));
    const revision=host.snapshot().revision,dialog=make('dialog');dialog.id='sheet-duplicate-dialog';
    const name=make('input');name.id='sheet-copy-name';name.maxLength=31;name.required=true;
    const suffix=(i:number)=>' ('+i+')';let n=2;name.value=sheet.name.slice(0,31-suffix(n).length)+suffix(n);
    while(model.sheets.some(s=>s.name.toLowerCase()===name.value.toLowerCase())){n++;name.value=sheet.name.slice(0,31-suffix(n).length)+suffix(n);}
    dialog.append(make('h2',t('sheetDuplicate')),label('sheetName',name),button('cancel','sheet-duplicate-cancel',()=>dialog.close(),false),button('dataApply','sheet-duplicate-apply',()=>{
      if(!host.isCurrent()||host.snapshot().revision!==revision)throw new OfficeError('conflict','Worksheet changed');
      const id=crypto.randomUUID(),command=duplicateSheet(host.snapshot(),sheet.id,name.value.trim(),id);
      if(executeCommand(command)){dialog.close();state2.sheetId=id;state2.row=state2.column=state2.anchorRow=state2.anchorColumn=1;state2.scrollTop=state2.scrollLeft=0;state2.calculatedRevision=undefined;host.render();}
    }));
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();name.select();
  },!!host.readOnly||!!filterResult));
  for (const [key, id, fn, axis] of [["sheetInsertRows", "sheet-insert-rows", insertRows, "rows"], ["sheetDeleteRows", "sheet-delete-rows", deleteRows, "rows"], ["sheetInsertColumns", "sheet-insert-columns", insertColumns, "columns"], ["sheetDeleteColumns", "sheet-delete-columns", deleteColumns, "columns"]] as const) management.append(button(key, id, () => {
    const range = selectionRange();
    changed(fn(host.snapshot(), sheet.id, axis === "rows" ? range.row : range.column, axis === "rows" ? range.rowCount : range.columnCount));
  }));
  for (const [key, id, axis, size, defaultPx] of [["sheetRowHeight", "sheet-row-height", "rows", "height", 24], ["sheetColumnWidth", "sheet-column-width", "columns", "width", 104]] as const) {
    const input = make("input");
    input.type = "number";
    input.id = id;
    input.min = "2";
    input.max = "2000";
    input.step = "1";
    const current:{height?:number;width?:number}|undefined = axis === "rows" ? sheet.rows[state2.row] : sheet.columns[state2.column];
    const sourceDefault=axis==='rows'?sheet.defaultGeometry?.rowHeight:sheet.defaultGeometry?.columnWidth;
    input.value = String(Math.round((current?.[size] ?? sourceDefault ?? defaultPx * 9525) / 9525));
    input.disabled = Boolean(host.readOnly);
    input.onchange = () => guard(() => {
      const range = selectionRange();
      changed(setDimensions(host.snapshot(), sheet.id, axis, axis === "rows" ? range.row : range.column, axis === "rows" ? range.rowCount : range.columnCount, { [size]: Math.round(Number(input.value) * EMU_PER_CSS_PIXEL) }));
    });
    management.append(label(key, input));
  }
  function setHidden(axis:'rows'|'columns',hidden:boolean){
    if(host.readOnly||filterResult)return;
    const range=selectionRange(),start=axis==='rows'?range.row:range.column,count=axis==='rows'?range.rowCount:range.columnCount,max=axis==='rows'?limits.rows:limits.columns;
    const cmd=setSheetDimensionsHidden(host.snapshot(),sheet.id,axis,start,count,hidden,max);
    if(executeCommand(cmd)){
      state2.calculatedRevision=undefined;
      if(hidden){
        const dims=axis==='rows'?sheet.rows:sheet.columns;
        let next=start+count;while(next<=max&&dims[next]?.hidden)next++;
        if(next>max){next=start-1;while(next>0&&dims[next]?.hidden)next--;}
        if(axis==='rows')state2.row=state2.anchorRow=next;else state2.column=state2.anchorColumn=next;
      }
      host.render();
    }
  }
  for(const [key,id,axis,hidden] of [['sheetHideRows','sheet-hide-rows','rows',true],['sheetUnhideRows','sheet-unhide-rows','rows',false],['sheetHideColumns','sheet-hide-columns','columns',true],['sheetUnhideColumns','sheet-unhide-columns','columns',false]] as const)management.append(button(key,id,()=>setHidden(axis,hidden),!!host.readOnly||!!filterResult));
  const dates = make("select");
  dates.id = "sheet-date-system";
  dates.disabled = Boolean(host.readOnly);
  for (const system of ["1900", "1904"]) {
    const o = make("option", system);
    o.value = system;
    dates.append(o);
  }
  dates.value = model.dateSystem;
  dates.onchange = () => guard(() => changed(patchCommand(host.snapshot(), "SHT-02", [{ op: "set", path: ["dateSystem"], value: dates.value }])));
  management.append(label("sheetDateSystem", dates));
  const openNames=()=>{
    const before=host.snapshot();if(before.document.kind!=='sheets')return;
    const book=before.document,dialog=make('dialog');dialog.id='sheet-name-manager-dialog';
    dialog.className='sheet-name-manager';
    const heading=make('h2',t('sheetNameManager'));heading.id='sheet-name-manager-title';dialog.setAttribute('aria-labelledby',heading.id);
    const select=make('select');select.id='sheet-defined-name-list';select.size=7;
    const name=make('input');name.id='sheet-defined-name';name.maxLength=255;name.spellcheck=false;
    const scope=make('select');scope.id='sheet-defined-name-scope';
    const global=make('option',t('sheetNameWorkbook'));global.value='';scope.append(global);
    for(const sh of book.sheets){const option=make('option',sh.name);option.value=sh.id;scope.append(option);}
    const source=make('textarea');source.id='sheet-defined-name-source';source.rows=3;source.maxLength=8192;source.dir='ltr';source.spellcheck=false;
    const comment=make('input');comment.id='sheet-defined-name-comment';comment.maxLength=255;
    const usage=make('p','','muted');usage.id='sheet-defined-name-usage';usage.setAttribute('aria-live','polite');
    const defs=book.definedNames??[];
    for(const [i,d]of defs.entries()){const option=make('option',d.name+' — '+(d.sheetId?book.sheets.find(s=>s.id===d.sheetId)?.name??d.sheetId:t('sheetNameWorkbook')));option.value=String(i);select.append(option);}
    let editing:number|undefined;
    const current=()=>{
      if(!host.isCurrent()||host.snapshot().revision!==before.revision)throw new OfficeError('conflict','Workbook changed');
      return host.snapshot();
    };
    const reset=()=>{
      editing=undefined;select.selectedIndex=-1;name.value='';scope.value='';comment.value='';
      const r=selectionRange(),prefix="'"+sheet.name.replaceAll("'","''")+"'!";
      const first='$'+columnLabel(r.column)+'$'+r.row,last='$'+columnLabel(r.column+r.columnCount-1)+'$'+(r.row+r.rowCount-1);
      source.value='='+prefix+first+(first===last?'':':'+last);usage.textContent='';remove.disabled=true;name.focus();
    };
    const load=(i:number)=>{
      const d=defs[i];if(!d)return;
      editing=i;name.value=d.name;scope.value=d.sheetId??'';source.value=d.source;comment.value=d.comment??'';
      const refs=definedNameUsage(book,d);usage.textContent=t('sheetNameUsage',{cells:refs.cells,definitions:refs.definitions});remove.disabled=false;
    };
    const remove=button('sheetNameDelete','sheet-defined-name-delete',()=>{
      if(editing===undefined)return;
      if(changed(changeDefinedName(current(),defs[editing],undefined)))dialog.close();
    },true);
    const actions=make('div','','sheet-name-manager-actions');
    actions.append(button('sheetNameNew','sheet-defined-name-new',reset,false),remove,
      button('cancel','sheet-defined-name-close',()=>dialog.close(),false),
      button('dataApply','sheet-defined-name-apply',()=>{
        const d={name:name.value.trim(),source:source.value.trim(),...(scope.value?{sheetId:scope.value}:{}),...(comment.value?{comment:comment.value}:{})};
        if(changed(changeDefinedName(current(),editing===undefined?undefined:defs[editing],d)))dialog.close();
      }));
    select.onchange=()=>load(Number(select.value));
    dialog.append(heading,label('sheetNameList',select),label('sheetNameIdentifier',name),label('sheetNameScope',scope),label('sheetNameRefersTo',source),label('sheetNameComment',comment),usage,actions);
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();
    if(defs.length){select.value='0';load(0);select.focus();}else reset();
  };
  management.append(button('sheetNameManager','sheet-name-manager',openNames,!!host.readOnly||host.format==='xls'));
  if(state2.auditTrace&&(state2.auditTrace.documentId!==model.documentId||state2.auditTrace.revision!==snapshot.revision))delete state2.auditTrace;
  const auditModeKeys={precedents:'sheetAuditPrecedents',dependents:'sheetAuditDependents',errors:'sheetAuditErrors',evaluate:'sheetAuditEvaluate'} as const;
  function openAudit(mode:keyof typeof auditModeKeys){
    if(hasHiddenFormulas(model))throw new OfficeError('unsupported',t('sheetProtectionHiddenTools'));
    const before=host.snapshot();if(before.document.kind!=='sheets')return;
    const doc=before.document,revision=before.revision,calc=state2.calculatedRevision===revision?state2.calculation:undefined;
    const selected={sheetId:sheet.id,row:state2.row,column:state2.column};
    const anchor=calc?.get(calculationKey(selected.sheetId,selected.row,selected.column))?.spill?.anchor??selected;
    const target=mode==='dependents'?selected:anchor;
    const dialog=make('dialog');dialog.id='sheet-audit-dialog';dialog.className='sheet-audit-dialog';
    const heading=make('h2',t(auditModeKeys[mode]));heading.id='sheet-audit-title';dialog.setAttribute('aria-labelledby',heading.id);
    const addressFor=(r:AuditCell&{rowCount?:number;columnCount?:number})=>{
      const a=cellLabel(r.row,r.column),b=cellLabel(r.row+(r.rowCount??1)-1,r.column+(r.columnCount??1)-1);
      return (doc.sheets.find(s=>s.id===r.sheetId)?.name??r.sheetId)+'!'+a+(a===b?'':':'+b);
    };
    const context=make('p',addressFor(target),'muted');context.dir='auto';
    const status=make('p','','muted');status.id='sheet-audit-status';status.setAttribute('role','status');
    const list=make('div','','sheet-audit-results');list.id='sheet-audit-results';
    const actions=make('div','','sheet-audit-actions');
    let worker:Worker|undefined,timer:ReturnType<typeof setTimeout>|undefined;
    const stop=()=>{if(timer!==undefined)clearTimeout(timer);worker?.terminate();worker=undefined;};
    const disposeAudit=registerWorkspaceCleanup(root2,stop);
    const close=()=>{disposeAudit();if(dialog.open)dialog.close();};
    const go=(r:AuditCell)=>{
      if(!host.isCurrent()||host.snapshot().revision!==revision){close();return;}
      close();
      if(r.sheetId===sheet.id){state2.navigate?.(r.row,r.column,r.row,r.column,true);return;}
      state2.sheetId=r.sheetId;state2.row=state2.anchorRow=r.row;state2.column=state2.anchorColumn=r.column;
      state2.scrollTop=state2.scrollLeft=0;state2.auditNavigate=r;host.render();
    };
    const hit=(r:AuditCell&{rowCount?:number;columnCount?:number},detail:string)=>{
      const item=make('button','','sheet-audit-hit');item.type='button';
      item.dataset.auditAddress=addressFor(r);item.append(make('strong',addressFor(r)),make('small',detail,'muted'));
      item.onclick=()=>go(r);list.append(item);
    };
    actions.append(button('cancel','sheet-audit-close',close,false));
    dialog.append(heading,context,status,list,actions);dialog.addEventListener('close',()=>{disposeAudit();dialog.remove();if(root2.isConnected)scroll.focus();},{once:true});root2.append(dialog);
    if(mode==='precedents'||mode==='dependents'){
      const report=mode==='precedents'?tracePrecedents(doc,target,calc):traceDependents(doc,target,calc);
      state2.auditTrace={documentId:doc.documentId,revision,mode,references:report.references};
      for(const r of report.references)hit(r,(r.name??'')+(r.spill?' #':''));
      status.textContent=t('sheetAuditPotential')+(report.incomplete||report.truncated?' · '+t('sheetAuditPartial'):'')+(report.references.length?'':' · '+t('sheetAuditNone'));
      paint();
    }else if(mode==='errors'){
      const report=findFormulaIssues(doc,calc);
      for(const issue of report.issues)hit(issue,issue.source+' · '+(issue.detail||t(issue.state==='unsupported'?'sheetUnsupported':issue.state==='stale'?'sheetStale':'sheetCalcError'))+(issue.reason==='cycle'?' · '+t('sheetAuditCycle'):''));
      status.textContent=(!calc?t('sheetStale')+' · ':'')+(report.issues.length?String(report.issues.length):t('sheetAuditNone'))+(report.truncated?' · '+t('sheetAuditPartial'):'');
    }else{
      const cell=doc.sheets.find(s=>s.id===target.sheetId)?.cells[target.row+':'+target.column]?.value;
      if(cell?.kind!=='formula'){status.textContent=t('sheetAuditNone');}
      else{
        status.textContent=t('sheetFormulaPending');const original=make('code',cell.source);original.dir='ltr';list.append(original);
        const stepPanel=make('div','','sheet-audit-step');stepPanel.id='sheet-audit-step';
        const finalPanel=make('p','','sheet-audit-final');finalPanel.id='sheet-audit-final';
        const position=make('small','','muted');position.id='sheet-audit-position';
        const back=button('sheetAuditBack','sheet-audit-back',()=>showStep(step-1),true),next=button('sheetAuditNext','sheet-audit-next',()=>showStep(step+1),true);
        actions.prepend(back,position,next);list.append(stepPanel,finalPanel);
        let step=0,trace:CalculationTrace|undefined;
        const display=(v:CalculatedValue|undefined)=>v?formatCellValue(v,'General',{locale:host.locale(),dateSystem:doc.dateSystem}):'';
        const stepValue=(s:CalculationTraceStep)=>{
          if(s.kind==='scalar')return display(s.value);
          if(s.kind==='array'||s.kind==='range')return (s.kind==='array'?t('formulaArgumentsTypeRangeArray'):t('sheetAddress'))+' '+s.rows+' × '+s.columns+(s.value?' · '+display(s.value):'');
          return s.kind==='lambda'?'LAMBDA':t(s.kind==='unsupported'?'sheetUnsupported':'sheetStale');
        };
        const showStep=(i:number)=>{
          if(!trace?.steps.length)return;
          step=Math.max(0,Math.min(i,trace.steps.length-1));const s=trace.steps[step]!;
          const expression=make('code',s.source);expression.dir='ltr';stepPanel.replaceChildren(expression,make('strong',stepValue(s)));
          position.textContent=(step+1)+' / '+trace.steps.length;back.disabled=step===0;next.disabled=step+1===trace.steps.length;
        };
        const unavailable=()=>{stop();if(dialog.isConnected)status.textContent=t('sheetAuditPartial');};
        try{
          worker=new Worker(new URL('./sheets-formula-audit-worker.js',import.meta.url),{type:'module'});
          worker.onmessage=(event:MessageEvent<{ok:boolean;trace?:CalculationTrace;final?:{state:CalculationCell['state'];value?:CalculatedValue;rows?:number;columns?:number}}>)=>{
            stop();if(!dialog.isConnected||!host.isCurrent()||host.snapshot().revision!==revision)return;
            if(!event.data.ok){unavailable();return;}
            trace=event.data.trace;const final=event.data.final;
            status.textContent=t('sheetAuditExecution')+(trace?.truncated?' · '+t('sheetAuditPartial'):'');
            if(final)finalPanel.textContent=t('sheetAuditResult')+': '+(display(final.value)||t(final.state==='unsupported'?'sheetUnsupported':final.state==='stale'?'sheetStale':'sheetCalcError'))+(final.rows?' · '+final.rows+' × '+final.columns:'');
            showStep(0);
          };
          worker.onerror=unavailable;
          const update=createWorkerCalculationUpdate(undefined,doc,revision);
          worker.postMessage({update,cell:target,maxRows:limits.rows,maxColumns:limits.columns},update.kind==='packed-full'?update.sheets.map(s=>s.numbers.buffer):[]);
          timer=setTimeout(unavailable,3500);
        }catch{unavailable();}
      }
    }
    dialog.showModal();
  }
  management.append(
    button('sheetAuditPrecedents','sheet-audit-precedents',()=>openAudit('precedents'),false),
    button('sheetAuditDependents','sheet-audit-dependents',()=>openAudit('dependents'),false),
    button('sheetAuditErrors','sheet-audit-errors',()=>openAudit('errors'),false),
    button('sheetAuditEvaluate','sheet-audit-evaluate',()=>openAudit('evaluate'),false),
    button('sheetAuditClear','sheet-audit-clear',()=>{delete state2.auditTrace;paint();},false)
  );

  const validationTypes={whole:'sheetValidationWhole',decimal:'sheetValidationDecimal',list:'sheetValidationList',date:'sheetValidationDate',time:'sheetValidationTime',textLength:'sheetValidationLength',custom:'sheetValidationCustom'} as const;
  function openValidation(){
    const before=host.snapshot();if(before.document.kind!=='sheets')return;
    const currentSheet=before.document.sheets.find(s=>s.id===sheet.id)!;
    const rules=currentSheet.dataValidations??[],dialog=make('dialog');dialog.id='sheet-validation-dialog';dialog.className='sheet-validation-dialog';
    const heading=make('h2',t('sheetValidation'));heading.id='sheet-validation-title';dialog.setAttribute('aria-labelledby',heading.id);
    const list=make('select');list.id='sheet-validation-rules';list.size=4;
    const rangeText=(ranges:readonly CellRange[])=>ranges.map(r=>cellLabel(r.row,r.column)+(r.rowCount===1&&r.columnCount===1?'':':'+cellLabel(r.row+r.rowCount-1,r.column+r.columnCount-1))).join(', ');
    for(const [i,rule]of rules.entries()){const o=make('option',t(validationTypes[rule.type])+' · '+rangeText(rule.ranges));o.value=String(i);list.append(o);}
    let index:number|undefined,ranges:CellRange[]=[selectionRange()];
    const rangeDisplay=make('span',rangeText(ranges));rangeDisplay.id='sheet-validation-range';
    const kind=make('select');kind.id='sheet-validation-type';
    for(const [value,key]of Object.entries(validationTypes)){const o=make('option',t(key));o.value=value;kind.append(o);}
    const op=make('select');op.id='sheet-validation-operator';
    for(const [value,symbol]of [['between','…'],['notBetween','¬ …'],['equal','='],['notEqual','≠'],['greaterThan','>'],['greaterThanOrEqual','≥'],['lessThan','<'],['lessThanOrEqual','≤']] as const){const o=make('option',symbol);o.value=value;op.append(o);}
    const field=(id:string,max=8192)=>{const n=make('input');n.id='sheet-validation-'+id;n.maxLength=max;n.spellcheck=false;return n;};
    const a=field('formula1'),b=field('formula2'),promptTitle=field('prompt-title',32),prompt=field('prompt',255),errorTitle=field('error-title',32),error=field('error',255);
    const checkbox=(id:string)=>{const n=make('input');n.type='checkbox';n.id='sheet-validation-'+id;return n;};
    const allow=checkbox('allow-blank'),dropdown=checkbox('dropdown'),inputMessage=checkbox('input-message'),errorMessage=checkbox('error-message');
    const style=make('select');style.id='sheet-validation-error-style';
    for(const [value,key]of [['stop','sheetValidationStop'],['warning','sheetValidationWarning'],['information','sheetValidationInformation']] as const){const o=make('option',t(key));o.value=value;style.append(o);}
    const opLabel=label('sheetConditionalOperator',op),aLabel=label('sheetValidationFormula1',a),bLabel=label('sheetValidationFormula2',b),dropLabel=label('sheetValidationDropdown',dropdown);
    const hint=make('p','','muted');hint.id='sheet-validation-hint';
    const refresh=()=>{
      const comparison=kind.value!=='list'&&kind.value!=='custom';
      opLabel.hidden=!comparison;bLabel.hidden=!comparison||!['between','notBetween'].includes(op.value);dropLabel.hidden=kind.value!=='list';
      hint.textContent=t(kind.value==='list'?'sheetValidationListHint':kind.value==='custom'?'sheetValidationCustomHint':'sheetValidationFormulaHint');
    };
    kind.onchange=refresh;op.onchange=refresh;
    const current=()=>{const snap=host.snapshot();if(!host.isCurrent()||snap.revision!==before.revision)throw new OfficeError('conflict','Worksheet changed');return snap;};
    const reset=()=>{
      index=undefined;list.selectedIndex=-1;ranges=[selectionRange()];rangeDisplay.textContent=rangeText(ranges);
      kind.value='list';op.value='between';a.value='';b.value='';allow.checked=true;dropdown.checked=true;inputMessage.checked=true;errorMessage.checked=true;style.value='stop';
      promptTitle.value=prompt.value=errorTitle.value=error.value='';remove.disabled=true;refresh();a.focus();
    };
    const load=(i:number)=>{
      const rule=rules[i];if(!rule)return;index=i;ranges=rule.ranges.map(r=>({...r}));rangeDisplay.textContent=rangeText(ranges);
      kind.value=rule.type;op.value=rule.operator??'between';a.value=rule.formula1;b.value=rule.formula2??'';
      allow.checked=rule.allowBlank;dropdown.checked=rule.showDropdown;inputMessage.checked=rule.showInputMessage;errorMessage.checked=rule.showErrorMessage;style.value=rule.errorStyle;
      promptTitle.value=rule.promptTitle??'';prompt.value=rule.prompt??'';errorTitle.value=rule.errorTitle??'';error.value=rule.error??'';remove.disabled=false;refresh();
    };
    const source=(value:string,type:SheetValidationType)=>{
      const v=value.trim();if(v.startsWith('='))return v;
      if(type==='list')return '="'+v.replaceAll('"','""')+'"';
      if(type==='date'&&/^\d{4}-\d{2}-\d{2}$/.test(v)){const [year,month,day]=v.split('-').map(Number);return '='+dateToSerial(year!,month!,day!,model.dateSystem);}
      if(type==='time'&&/^\d{1,2}:\d{2}(?::\d{2})?$/.test(v)){const [h,m,s=0]=v.split(':').map(Number);if(h!>23||m!>59||s>59)throw new OfficeError('invalid','Invalid time');return '='+((h!*3600+m!*60+s)/86400);}
      return '='+v;
    };
    const remove=button('sheetNameDelete','sheet-validation-delete',()=>{if(index!==undefined&&changed(changeValidationRule(current(),sheet.id,index,undefined)))dialog.close();},true);
    const apply=button('dataApply','sheet-validation-apply',()=>{
      const type=kind.value as SheetValidationType,comparison=type!=='list'&&type!=='custom';
      const rule:SheetValidationRule={ranges,type,...comparison?{operator:op.value as ConditionalOperator}:{},formula1:source(a.value,type),...bLabel.hidden?{}:{formula2:source(b.value,type)},allowBlank:allow.checked,showDropdown:type==='list'&&dropdown.checked,showInputMessage:inputMessage.checked,showErrorMessage:errorMessage.checked,errorStyle:style.value as SheetValidationRule['errorStyle'],...(promptTitle.value?{promptTitle:promptTitle.value}:{}),...(prompt.value?{prompt:prompt.value}:{}),...(errorTitle.value?{errorTitle:errorTitle.value}:{}),...(error.value?{error:error.value}:{})};
      if(changed(changeValidationRule(current(),sheet.id,index,rule)))dialog.close();
    });
    list.onchange=()=>load(Number(list.value));
    const actions=make('div','','sheet-audit-actions');actions.append(button('sheetNameNew','sheet-validation-new',reset,false),remove,button('cancel','sheet-validation-close',()=>dialog.close(),false),apply);
    dialog.append(heading,label('sheetValidationRules',list),label('sheetAddress',rangeDisplay),label('sheetValidationType',kind),opLabel,aLabel,bLabel,hint,label('sheetValidationAllowBlank',allow),dropLabel,label('sheetValidationInputMessage',inputMessage),label('sheetValidationTitle',promptTitle),label('sheetValidationPrompt',prompt),label('sheetValidationErrorMessage',errorMessage),label('sheetValidationErrorStyle',style),label('sheetValidationTitle',errorTitle),label('sheetValidationError',error),actions);
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();
    const active=rules.findIndex(r=>r.ranges.some(x=>contains2(x,state2.row,state2.column)));
    if(active>=0){list.value=String(active);load(active);list.focus();}else reset();
  }
  management.append(button('sheetValidation','sheet-validation-open',openValidation,!!host.readOnly||host.format==='xls'));
  function openPivot(){
    const before=host.snapshot();if(before.document.kind!=='sheets')return;
    const doc=before.document,existing=sheet.pivot,dialog=make('dialog');dialog.id='sheet-pivot-dialog';dialog.className='sheet-validation-dialog';
    const heading=make('h2',t('sheetPivot'));heading.id='sheet-pivot-title';dialog.setAttribute('aria-labelledby',heading.id);
    const sourceSheet=make('select');sourceSheet.id='sheet-pivot-source-sheet';
    for(const sh of doc.sheets){const o=make('option',sh.name);o.value=sh.id;sourceSheet.append(o);}
    const rangeInput=make('input');rangeInput.id='sheet-pivot-source-range';rangeInput.spellcheck=false;
    const rangeText=(r:CellRange)=>cellLabel(r.row,r.column)+':'+cellLabel(r.row+r.rowCount-1,r.column+r.columnCount-1);
    let selected=selectionRange();if(!existing&&selected.rowCount===1&&selected.columnCount===1)selected=currentDataRegion(before,sheet.id,state2.row,state2.column);
    sourceSheet.value=existing?.sourceSheetId??sheet.id;rangeInput.value=rangeText(existing?.source??selected);
    const parseRange=(value:string):CellRange=>{
      const m=/^\$?([A-Za-z]{1,3})\$?([1-9]\d*):\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(value.trim());
      if(!m)throw new OfficeError('invalid',t('sheetInputInvalid'));
      const col=(v:string)=>[...v.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0),r=Number(m[2]),c=col(m[1]!),rr=Number(m[4]),cc=col(m[3]!);
      const result={row:r,column:c,rowCount:rr-r+1,columnCount:cc-c+1};assertCellRange(result,100000);return result;
    };
    const field=(id:string)=>{const n=make('select');n.id='sheet-pivot-'+id;return n;};
    const rows=field('rows'),columns=field('columns'),values=field('values'),filter=field('filter'),filterValue=field('filter-value'),aggregate=field('aggregate');
    const aggregates={sum:'sheetPivotSum',count:'sheetPivotCount',average:'sheetPivotAverage',min:'sheetConditionalMin',max:'sheetConditionalMax'} as const;
    for(const [v,key]of Object.entries(aggregates)){const o=make('option',t(key));o.value=v;aggregate.append(o);}
    aggregate.value=existing?.aggregate??'sum';
    const name=make('input');name.id='sheet-pivot-name';name.maxLength=255;
    let i=1;while(doc.sheets.some(s=>s.pivot?.name==='PivotTable'+i))i++;name.value=existing?.name??'PivotTable'+i;
    const destination=make('select');destination.id='sheet-pivot-destination';
    const fresh=make('option',t('sheetPivotNewSheet'));fresh.value='new';destination.append(fresh);
    for(const sh of doc.sheets){const o=make('option',sh.name);o.value=sh.id;destination.append(o);}
    destination.value=existing?sheet.id:'new';destination.disabled=!!existing;
    const newName=make('input');newName.id='sheet-pivot-new-name';newName.maxLength=31;
    let next=1;while(doc.sheets.some(s=>s.name.toLowerCase()===('Pivot'+next).toLowerCase()))next++;newName.value='Pivot'+next;
    const anchor=make('input');anchor.id='sheet-pivot-anchor';anchor.value=existing?cellLabel(existing.output.row,existing.output.column):'A1';
    const nameLabel=label('sheetNameIdentifier',newName);nameLabel.hidden=destination.value!=='new';destination.onchange=()=>{nameLabel.hidden=destination.value!=='new';};
    const status=make('p','','muted');status.id='sheet-pivot-status';status.setAttribute('role','status');
    let source:PivotSource|undefined,loadedKey='',initial=true;
    const optionsFor=(target:HTMLSelectElement,headers:readonly string[],optional:boolean,desired:string)=>{
      target.replaceChildren();if(optional){const o=make('option',t('sheetPivotNone'));o.value='';target.append(o);}
      headers.forEach((header,i)=>{const o=make('option',header);o.value=String(i);target.append(o);});
      if([...target.options].some(o=>o.value===desired))target.value=desired;
    };
    const showFilter=()=>{
      filterValue.replaceChildren();const all=make('option',t('sheetPivotAll'));all.value='';filterValue.append(all);filterValue.disabled=filter.value===''||!source;
      if(filter.value!==''&&source){for(const [i,v]of source.shared[Number(filter.value)]!.entries()){const o=make('option',v.kind==='blank'?t('sheetPivotBlank'):formatCellValue(v,'General',{locale:host.locale(),dateSystem:doc.dateSystem}));o.value=String(i);filterValue.append(o);}}
    };
    const load=()=>{
      const r=parseRange(rangeInput.value);source=readPivotSource(doc,sourceSheet.value,r);loadedKey=sourceSheet.value+'!'+rangeText(r);
      const old=[rows.value,columns.value,values.value,filter.value];
      const defaults=[String(existing?.rowField??0),existing?.columnField!==undefined?String(existing.columnField):'',String(existing?.valueField??Math.max(1,source.headers.length-1)),existing?.filterField!==undefined?String(existing.filterField):''];
      const [a,b,c,d]=initial?defaults:old;
      optionsFor(rows,source.headers,false,a!);optionsFor(columns,source.headers,true,b!);optionsFor(values,source.headers,false,c!);optionsFor(filter,source.headers,true,d!);showFilter();
      if(initial&&existing?.filterValue!==undefined&&filter.value!==''){const i=source.shared[Number(filter.value)]!.findIndex(v=>JSON.stringify(v)===JSON.stringify(existing.filterValue));if(i>=0)filterValue.value=String(i);}
      initial=false;status.textContent=t('sheetPivotRecords',{count:source.records.length});apply.disabled=false;
    };
    const invalidate=()=>{source=undefined;loadedKey='';apply.disabled=true;status.textContent=t('sheetPivotLoadFields');};sourceSheet.onchange=invalidate;rangeInput.oninput=invalidate;filter.onchange=showFilter;
    const loadButton=button('sheetPivotLoadFields','sheet-pivot-load-fields',load,false);
    const apply=button('dataApply','sheet-pivot-apply',()=>{
      if(host.snapshot().revision!==before.revision||!host.isCurrent())throw new OfficeError('conflict','Workbook changed');
      const r=parseRange(rangeInput.value);if(!source||loadedKey!==sourceSheet.value+'!'+rangeText(r))throw new OfficeError('conflict','Load pivot fields again');
      const m=/^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(anchor.value.trim());if(!m)throw new OfficeError('invalid',t('sheetInputInvalid'));
      const column=[...m[1]!.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0),row=Number(m[2]),valueField=Number(values.value),agg=aggregate.value as PivotAggregate;
      const caption=existing&&existing.aggregate===agg&&existing.valueField===valueField&&existing.sourceSheetId===sourceSheet.value?existing.caption:({sum:'Sum',count:'Count',average:'Average',min:'Min',max:'Max'}[agg]+' of '+source.headers[valueField]);
      const layout:PivotLayout={name:name.value.trim(),sourceSheetId:sourceSheet.value,source:r,rowField:Number(rows.value),...columns.value!==''?{columnField:Number(columns.value)}:{},valueField,aggregate:agg,...filter.value!==''?{filterField:Number(filter.value)}:{},...filter.value!==''&&filterValue.value!==''?{filterValue:source.shared[Number(filter.value)]![Number(filterValue.value)] as PivotScalar}:{},caption,totalCaption:existing?.totalCaption??'Grand Total',allCaption:'(All)',blankCaption:'(blank)',row,column};
      const target=existing?sheet.id:destination.value==='new'?crypto.randomUUID():destination.value,cmd=existing?updatePivotTable(before,target,layout):createPivotTable(before,target,layout,destination.value==='new'?newName.value.trim():undefined);
      if(executeCommand(cmd)){dialog.close();state2.sheetId=target;state2.row=state2.anchorRow=row;state2.column=state2.anchorColumn=column;state2.scrollLeft=state2.scrollTop=0;state2.calculatedRevision=undefined;host.render();}
    },true);
    const actions=make('div','','sheet-audit-actions');actions.append(button('cancel','sheet-pivot-close',()=>dialog.close(),false),apply);
    dialog.append(heading,label('sheetNameIdentifier',name),label('sheetPivotSource',sourceSheet),label('sheetAddress',rangeInput),loadButton,status,label('sheetPivotRows',rows),label('sheetPivotColumns',columns),label('sheetPivotValues',values),label('sheetPivotAggregate',aggregate),label('sheetPivotFilter',filter),label('sheetPivotFilterValue',filterValue),label('sheetPivotDestination',destination),nameLabel,label('sheetAddress',anchor),actions);
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();
    try{load();}catch{invalidate();}
  }
  management.append(button('sheetPivot','sheet-pivot-open',openPivot,!!host.readOnly||host.format==='xls'||!!filterResult),
    button('sheetPivotRefresh','sheet-pivot-refresh',()=>changed(refreshPivotTable(host.snapshot(),sheet.id)),!!host.readOnly||!sheet.pivot||host.format==='xls'),
    button('sheetPivotRemove','sheet-pivot-remove',()=>{
      const dialog=make('dialog');dialog.id='sheet-pivot-remove-dialog';dialog.className='sheet-validation-alert';
      dialog.append(make('p',t('sheetPivotRemoveConfirm')),button('cancel','sheet-pivot-remove-cancel',()=>dialog.close(),false),button('sheetPivotRemove','sheet-pivot-remove-apply',()=>{if(changed(removePivotTable(host.snapshot(),sheet.id)))dialog.close();}));
      dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();
    },!!host.readOnly||!sheet.pivot||host.format==='xls'));
  const updateView = (patch:SheetView) => {
    const snap = host.snapshot();
    if (snap.document.kind !== "sheets") return;
    const index = snap.document.sheets.findIndex((s) => s.id === sheet.id);
    changed(patchCommand(snap, "SHT-02", [{ op: "set", path: ["sheets", index, "view"], value: { ...sheet.view, ...patch } }]));
  };
  management.append(button("sheetFreeze", "sheet-freeze", () => updateView({ frozenRows: state2.row - 1, frozenColumns: state2.column - 1 })), button("sheetUnfreeze", "sheet-unfreeze", () => updateView({ frozenRows: 0, frozenColumns: 0 })), button("sheetRtl", "sheet-rtl", () => updateView({ rightToLeft: !sheet.view?.rightToLeft })), button("sheetShowGrid", "sheet-grid-lines", () => updateView({ showGridLines: sheet.view?.showGridLines === false })));
  controls2.append(management);
  root2.append(controls2);
  const bar = make("div", "", "sheets-formula-bar");
  const address = make("input");
  address.id = "sheets-address";
  address.setAttribute("aria-label", t("sheetAddress"));
  address.spellcheck = false;
  const formula = make("textarea");
  formula.rows=1;formula.wrap="soft";
  formula.id = "sheets-formula";
  formula.setAttribute("aria-label", t("sheetFormula"));
  formula.dir = "auto";
  formula.spellcheck = false;
  formula.autocomplete = "off";
  formula.readOnly = Boolean(host.readOnly);
  const insertFunction=make("button", "\u0192x", "sheets-fx");
  insertFunction.type="button";insertFunction.id="sheets-insert-function";insertFunction.title=t("formulaInsertFunction");insertFunction.setAttribute("aria-label",t("formulaInsertFunction"));insertFunction.disabled=Boolean(host.readOnly);
  const dropdownButton=button('sheetValidationChoose','sheet-validation-dropdown-open',()=>{
    const before=host.snapshot();if(before.document.kind!=='sheets')return;
    assertSpillAnchor();const row=state2.row,column=state2.column;
    const choices=validationListChoices(before.document,sheet.id,row,column,()=>performance.now()),dialog=make('dialog');dialog.id='sheet-validation-choices';dialog.className='sheet-validation-dialog';
    const heading=make('h2',t('sheetValidationChoose'));dialog.append(heading);
    const choicesList=make('select');choicesList.id='sheet-validation-options';choicesList.size=Math.min(10,Math.max(2,choices.length));choicesList.setAttribute('aria-label',t('sheetValidationChoose'));
    for(const [i,v]of choices.entries()){const o=make('option',formatCellValue(v,'General',{locale:host.locale(),dateSystem:model.dateSystem}));o.value=String(i);choicesList.append(o);}
    const applyChoice=()=>{
      if(host.snapshot().revision!==before.revision||!host.isCurrent())throw new OfficeError('conflict','Validation list changed');
      const value=choices[Number(choicesList.value)];if(!value)return;
      const old=sheet.cells[row+':'+column],{richText,...rest}=old??{value:{kind:'blank' as const}};
      if(changed(setCells(before,sheet.id,[{row,column,cell:{...rest,value}}])))dialog.close();
    };
    const apply=button('dataApply','sheet-validation-choice-apply',applyChoice,!choices.length);
    choicesList.ondblclick=()=>guard(applyChoice);
    const actions=make('div','','sheet-audit-actions');actions.append(button('cancel','sheet-validation-choice-cancel',()=>dialog.close(),false),apply);
    dialog.append(choicesList,actions);dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();if(choices.length)choicesList.selectedIndex=0;
  });
  dropdownButton.hidden=true;dropdownButton.title=t('sheetValidationChoose');
  const formulaCancel=make('button','×','sheets-formula-action');formulaCancel.type='button';formulaCancel.id='sheets-formula-cancel';
  const formulaAccept=make('button','✓','sheets-formula-action');formulaAccept.type='button';formulaAccept.id='sheets-formula-accept';
  for(const [control,key]of [[formulaCancel,'cancel'],[formulaAccept,'dataApply']] as const){control.title=t(key);control.setAttribute('aria-label',t(key));control.onpointerdown=event=>{if(event.button===0)event.preventDefault();};control.onmousedown=event=>{if(event.button===0)event.preventDefault();};}
  const formulaExpand=make('button','','sheets-formula-action');formulaExpand.type='button';formulaExpand.id='sheets-formula-expand';formulaExpand.setAttribute('aria-controls',formula.id);formulaExpand.setAttribute('aria-keyshortcuts','Control+Shift+U Meta+Shift+U');
  formulaExpand.onpointerdown=event=>{if(event.button===0)event.preventDefault();};formulaExpand.onmousedown=event=>{if(event.button===0)event.preventDefault();};
  function setFormulaExpanded(expanded:boolean):void{
    state2.formulaExpanded=expanded;bar.classList.toggle('expanded',expanded);formula.rows=expanded?4:1;
    const label=t(expanded?'sheetFormulaCollapse':'sheetFormulaExpand');formulaExpand.title=label;formulaExpand.setAttribute('aria-label',label);formulaExpand.setAttribute('aria-expanded',String(expanded));formulaExpand.textContent=expanded?'⌃':'⌄';
  }
  formulaExpand.onclick=()=>{if(host.composing())return;setFormulaExpanded(!state2.formulaExpanded);if(document.activeElement===formula)formulaAssistant.update(formula);};
  setFormulaExpanded(!!state2.formulaExpanded);
  formulaCancel.onclick=()=>{if(!host.composing()&&!argumentSessionActive)cancelInput();};
  formulaAccept.onclick=()=>{if(!host.composing()&&!argumentSessionActive)applyInput(editing?editor.value:formula.value);};
  bar.append(address, formulaCancel, formulaAccept, insertFunction, formula,dropdownButton,formulaExpand);
  root2.append(bar);
  const validationPrompt=make('div','','sheet-validation-prompt');validationPrompt.id='sheet-validation-prompt-display';validationPrompt.hidden=true;validationPrompt.setAttribute('role','status');root2.append(validationPrompt);
  const scroll = make("div", "", "sheets-scroll");
  scroll.id = "sheets-scroll";
  scroll.dataset.rtl = String(Boolean(sheet.view?.rightToLeft));
  scroll.tabIndex = 0;
  scroll.dir = "ltr";
  scroll.setAttribute("role", "grid");
  scroll.setAttribute("aria-label", t("sheetGrid"));
  scroll.setAttribute("aria-rowcount", String(limits.rows));
  scroll.setAttribute("aria-colcount", String(limits.columns));
  scroll.setAttribute("aria-multiselectable", "true");
  scroll.setAttribute("aria-readonly", String(Boolean(host.readOnly)));
  const plane = make("div", "", "sheets-plane");
  scroll.append(plane);
  root2.append(scroll);
  const rowOverrides={...sheet.rows};
  if(filteredRows)for(const row of filteredRows)rowOverrides[row]={...rowOverrides[row],hidden:true};
  const rows = new GridAxis(limits.rows, (sheet.defaultGeometry?.rowHeight??24*9525)/9525, rowOverrides, "height"), columns = new GridAxis(limits.columns, (sheet.defaultGeometry?.columnWidth??104*9525)/9525, sheet.columns, "width");
  const headerWidth = 46, headerHeight = 26;
  const totalHeight = Math.min(3e7, rows.total + headerHeight), totalWidth = Math.min(3e7, columns.total + headerWidth);
  plane.style.height = totalHeight + "px";
  plane.style.width = totalWidth + "px";
  const displayRowScale = (rows.total + headerHeight) / totalHeight, displayColScale = (columns.total + headerWidth) / totalWidth;
  const layer = make("div", "", "sheets-cell-layer");
  // The plane supplies the logical scroll range. Native CSS sticky keeps the
  // bounded viewport layer anchored even during compositor-only scrolling,
  // before a scroll event or JavaScript repaint can run.
  plane.append(layer);
  const chartLayer=make('div','','sheets-chart-layer');Object.assign(chartLayer.style,{position:'absolute',inset:'0',pointerEvents:'none',overflow:'hidden',zIndex:'3'});layer.append(chartLayer);
  const columnBand=make('div','','sheets-header-band sheets-column-band'),rowBand=make('div','','sheets-header-band sheets-row-band');
  columnBand.style.height=headerHeight+'px';rowBand.style.width=headerWidth+'px';
  columnBand.setAttribute('aria-hidden','true');rowBand.setAttribute('aria-hidden','true');
  layer.append(columnBand,rowBand);
  let chartRevision:string|undefined;
  const chartNodes=new Map<number,HTMLDivElement>();
  const svgNS='http://www.w3.org/2000/svg';
  function chartElement(chart:DeepReadonly<SheetChart>,revision:number|undefined,index:number):HTMLDivElement{
    const box=make('div','','sheets-chart');box.dataset.chartType=chart.kind;box.dataset.chartIndex=String(index);
    Object.assign(box.style,{position:'absolute',background:'#ffffff',color:'#20252d',border:'1px solid #a8b2bf',overflow:'hidden',boxSizing:'border-box',pointerEvents:'auto'});
    if(!host.readOnly&&host.format!=='xls'){box.tabIndex=0;box.ondblclick=()=>guard(()=>{loadChart(index);chartDialog.showModal();});box.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();e.stopPropagation();guard(()=>{loadChart(index);chartDialog.showModal();});}};}
    const get=(row:number,col:number):CalculatedValue|undefined=>{
      const cell=sheet.cells[row+':'+col],r=revision===snapshot.revision?state2.calculation?.get(calculationKey(sheet.id,row,col)):undefined;
      if(r?.spill)return r.state==='valid'?r.value:undefined;
      if(!cell)return undefined;if(cell.value.kind!=='formula')return cell.value;
      return r?.state==='valid'?r.value:undefined;
    };
    const labelValue=(row:number,col:number)=>{const v=get(row,col);return v&&'value'in v?String(v.value):'';};
    const points=Math.min(200,chart.categories.rowCount),indices=Array.from({length:points},(_,i)=>i).filter(i=>!sheet.rows[chart.categories.row+i]?.hidden&&!filteredRows?.has(chart.categories.row+i));
    const names=indices.map(i=>labelValue(chart.categories.row+i,chart.categories.column));
    const xNumbers=indices.map(i=>{const v=get(chart.categories.row+i,chart.categories.column);return v?.kind==='number'?v.value:null;});
    const series=chart.series.map((s,i)=>({i,label:s.label?labelValue(s.label.row,s.label.column):columnLabel(s.values.column),values:indices.map(i=>{const v=get(s.values.row+i,s.values.column);return v?.kind==='number'?v.value:null;}),color:s.color?'#'+s.color:chartPalette[i%chartPalette.length]!,line:chart.kind==='line'||chart.kind==='combo'&&i>=chart.comboColumnCount!,secondary:chart.kind==='combo'&&!!chart.secondaryAxis&&i>=chart.comboColumnCount!})).filter(s=>!sheet.columns[chart.series[s.i]!.values.column]?.hidden);
    const svg=document.createElementNS(svgNS,'svg');svg.setAttribute('viewBox','0 0 560 280');svg.setAttribute('width','100%');svg.setAttribute('height','100%');svg.setAttribute('role','img');svg.setAttribute('aria-label',chart.title??t(chartKinds[chart.kind]));box.append(svg);
    const n=(tag:string,attrs:Record<string,string|number>,text?:string,parent:SVGElement=svg)=>{const e=document.createElementNS(svgNS,tag);for(const [k,v]of Object.entries(attrs))e.setAttribute(k,String(v));if(text!==undefined)e.textContent=text;parent.append(e);return e;};
    const label=(x:number,y:number,text:string,anchor='start',attrs:Record<string,string|number>={})=>n('text',{x,y,fill:'#334155','font-size':11,'text-anchor':anchor,...attrs},text.slice(0,55));
    const fmt=(v:number)=>Number.isFinite(v)?String(Number(v.toPrecision(5))):'';
    const circular=chart.kind==='pie'||chart.kind==='doughnut',vals=series.flatMap(s=>s.values.filter((v):v is number=>v!==null)),legend=chart.legend??'right';
    if(chart.title)label(280,21,chart.title,'middle',{'font-size':15,'font-weight':600,'data-chart-title':'true'});
    if(!vals.length||circular&&(vals.some(v=>v<0)||!vals.some(v=>v>0))||chart.kind==='scatter'&&!xNumbers.some(v=>v!==null)){label(280,140,t('sheetChartNoData'),'middle');return box;}
    if(chart.categories.rowCount>points)label(8,chart.title?35:15,t('sheetChartLimited'));
    const titleTop=chart.title?42:18;
    const top=titleTop+(legend==='top'?26:0),bottom=244-(legend==='bottom'?26:0)-(chart.xAxis?.title?16:0);
    const left=66+(legend==='left'?110:0)+(chart.yAxis?.title?10:0),right=535-(legend==='right'?110:0)-(chart.secondaryAxis?54:0);
    const w=Math.max(80,right-left),h=Math.max(65,bottom-top);
    const legendItems=circular?names.map((name,i)=>({label:name||String(i+1),color:chartPalette[i%chartPalette.length]!})):series;
    if(legend!=='none'){
      const vertical=legend==='right'||legend==='left',items=legendItems.slice(0,vertical?Math.min(12,Math.floor(h/16)):4);
      for(const [i,item]of items.entries()){
        const x=vertical?(legend==='left'?10:450):25+i*135,y=vertical?top+13+i*16:legend==='top'?titleTop+14:271;
        n('rect',{x,y:y-9,width:9,height:9,fill:item.color,'data-chart-legend':'true'});label(x+14,y,item.label.slice(0,vertical?14:18));
      }
    }
    if(circular){
      const s=series[0]!;const total=s.values.reduce<number>((sum,v)=>sum+(v??0),0);
      if(!Number.isFinite(total)||total<=0){label(280,140,t('sheetChartNoData'),'middle');return box;}
      const cx=left+w/2,cy=top+h/2,r=Math.max(20,Math.min(w,h)*.46);
      const inner=chart.kind==='doughnut'?r*(chart.holeSize??50)/100:0;
      let angle=-Math.PI/2;
      for(const [i,v]of s.values.entries()){
        if(!v)continue;const delta=v/total*2*Math.PI,end=angle+delta,color=chartPalette[i%chartPalette.length]!,x=(a:number,radius:number)=>cx+radius*Math.cos(a),y=(a:number,radius:number)=>cy+radius*Math.sin(a);
        if(delta>=2*Math.PI-1e-10)n('circle',{cx,cy,r,fill:color});
        else {
          const outer='M '+x(angle,r)+' '+y(angle,r)+' A '+r+' '+r+' 0 '+(delta>Math.PI?1:0)+' 1 '+x(end,r)+' '+y(end,r);
          const close=inner?' L '+x(end,inner)+' '+y(end,inner)+' A '+inner+' '+inner+' 0 '+(delta>Math.PI?1:0)+' 0 '+x(angle,inner)+' '+y(angle,inner)+' Z':' L '+cx+' '+cy+' Z';
          n('path',{d:outer+close,fill:color,stroke:'#fff','stroke-width':1,'data-chart-point':i});
        }
        if(chart.dataLabels&&s.values.length<=24){const a=angle+delta/2,rad=inner?(inner+r)/2:r*.68;label(x(a,rad),y(a,rad)+4,fmt(v),'middle',{'data-chart-value-label':'true',fill:'#152331'});}
        angle=end;
      }
      if(inner&&s.values.filter(v=>v!==null&&v>0).length===1)n('circle',{cx,cy,r:inner,fill:'#fff','data-chart-hole':'true'});
      if(inner)svg.setAttribute('data-chart-hole-size',String(chart.holeSize??50));
      return box;
    }
    const axisScale=(numbers:number[],settings:DeepReadonly<SheetChartAxis>|undefined,zero=true)=>{
      const norm=Math.max(1,...numbers.map(Math.abs),Math.abs(settings?.minimum??0),Math.abs(settings?.maximum??0)),scaled=numbers.map(v=>v/norm);
      let lo=settings?.minimum!==undefined?settings.minimum/norm:Math.min(...scaled,...zero?[0]:[]),hi=settings?.maximum!==undefined?settings.maximum/norm:Math.max(...scaled,...zero?[0]:[]);
      if(!Number.isFinite(lo))lo=0;if(!Number.isFinite(hi))hi=1;if(hi<=lo){if(settings?.maximum!==undefined&&settings.minimum===undefined)lo=hi-1;else hi=lo+1;}
      const ratio=(v:number)=>(v/norm-lo)/(hi-lo),clamp=(v:number)=>Math.max(0,Math.min(1,ratio(v)));
      const ticks:number[]=[];
      if(settings?.majorUnit!==undefined){
        const unit=settings.majorUnit/norm,first=Math.ceil(lo/unit)*unit;
        if(Number.isFinite(first)&&unit>0&&(hi-lo)/unit<=20)for(let a=first,j=0;a<=hi+unit*1e-8&&j<21;a+=unit,j++)ticks.push(a*norm);
      }
      if(!ticks.length)for(let i=0;i<=4;i++)ticks.push((lo+(hi-lo)*i/4)*norm);
      return {ratio,clamp,ticks};
    };
    const primary=axisScale(series.filter(s=>!s.secondary).flatMap(s=>s.values.filter((v):v is number=>v!==null)),chart.yAxis);
    const secondaryScale=chart.secondaryAxis?axisScale(series.filter(s=>s.secondary).flatMap(s=>s.values.filter((v):v is number=>v!==null)),chart.secondaryAxis):undefined;
    const horizontal=chart.kind==='bar',scatter=chart.kind==='scatter',xs=scatter?axisScale(xNumbers.filter((v):v is number=>v!==null),chart.xAxis,false):undefined;
    const y=(v:number,scale=primary)=>top+h*(1-scale.clamp(v)),vx=(v:number)=>left+w*primary.clamp(v);
    for(const value of primary.ticks){
      if(horizontal){const xx=vx(value);n('line',{x1:xx,y1:top,x2:xx,y2:bottom,stroke:'#e5e7eb'});label(xx,bottom+14,fmt(value),'middle');}
      else{const yy=y(value);n('line',{x1:left,y1:yy,x2:left+w,y2:yy,stroke:'#e5e7eb'});label(left-6,yy+4,fmt(value),'end');}
    }
    if(secondaryScale){for(const v of secondaryScale.ticks)label(left+w+6,y(v,secondaryScale)+4,fmt(v));n('line',{x1:left+w,y1:top,x2:left+w,y2:bottom,stroke:'#64748b','data-chart-secondary-axis':'true'});}
    if(chart.yAxis?.title)label(horizontal?left+w/2:12,horizontal?bottom+29:top+h/2,chart.yAxis.title,'middle',horizontal?{}:{transform:'rotate(-90 12 '+(top+h/2)+')'});
    if(chart.xAxis?.title)label(horizontal?12:left+w/2,horizontal?top+h/2:bottom+29,chart.xAxis.title,'middle',horizontal?{transform:'rotate(-90 12 '+(top+h/2)+')'}:{});
    if(chart.secondaryAxis?.title)label(552,top+h/2,chart.secondaryAxis.title,'middle',{transform:'rotate(90 552 '+(top+h/2)+')'});
    if(horizontal)n('line',{x1:vx(0),y1:top,x2:vx(0),y2:bottom,stroke:'#526174'});
    else n('line',{x1:left,y1:y(0),x2:left+w,y2:y(0),stroke:'#526174'});
    const step=(horizontal?h:w)/Math.max(1,names.length),stride=Math.max(1,Math.ceil(names.length/8));
    if(xs){for(const v of xs.ticks){const x=left+w*xs.clamp(v);label(x,bottom+14,fmt(v),'middle');}}
    else for(const [i,name]of names.entries())if(i%stride===0)label(horizontal?left-6:left+(i+.5)*step,horizontal?top+(i+.5)*step+4:bottom+14,name||String(i+1),horizontal?'end':'middle');
    // Clip all data geometry to the plot area; axis labels are outside.
    const clipId='sheet-chart-clip-'+index,defs=n('defs',{}),clip=n('clipPath',{id:clipId},undefined,defs);n('rect',{x:left,y:top,width:w,height:h},undefined,clip);
    const group=n('g',{'clip-path':'url(#'+clipId+')'});
    const barSeries=series.filter(s=>!s.line),barWidth=Math.max(.3,step*.72/Math.max(1,barSeries.length));
    for(const s of series){
      const scale=s.secondary&&secondaryScale?secondaryScale:primary,base=y(0,scale),isBar=chart.kind==='column'||horizontal||chart.kind==='combo'&&!s.line;
      if(isBar){
        const j=barSeries.indexOf(s);
        for(const [i,v]of s.values.entries())if(v!==null){
          if(horizontal){const zero=vx(0),x=vx(v),yy=top+i*step+step*.14+j*barWidth;n('rect',{x:Math.min(zero,x),y:yy,width:Math.max(.4,Math.abs(x-zero)),height:barWidth,fill:s.color,'data-chart-point':i},undefined,group);if(chart.dataLabels&&names.length<=24)label(x,yy+barWidth/2+3,fmt(v),v>=0?'end':'start',{'data-chart-value-label':'true'});}
          else{const xx=left+i*step+step*.14+j*barWidth,yy=y(v,scale);n('rect',{x:xx,y:Math.min(base,yy),width:barWidth,height:Math.max(.4,Math.abs(yy-base)),fill:s.color,'data-chart-point':i},undefined,group);if(chart.dataLabels&&names.length<=24)label(xx+barWidth/2,yy-4,fmt(v),'middle',{'data-chart-value-label':'true'});}
        }
      }else if(scatter&&xs){
        for(const [i,v]of s.values.entries()){const x=xNumbers[i];if(v===null||x===null||x===undefined||xs.ratio(x)<0||xs.ratio(x)>1||scale.ratio(v)<0||scale.ratio(v)>1)continue;const xx=left+w*xs.clamp(x),yy=y(v,scale);n('circle',{cx:xx,cy:yy,r:3.4,fill:s.color,'data-chart-point':i},undefined,group);if(chart.dataLabels&&names.length<=24)label(xx,yy-6,fmt(v),'middle',{'data-chart-value-label':'true'});}
      }else{
        const segments:{x:number;y:number;v:number}[][]=[];let current:{x:number;y:number;v:number}[]=[];
        for(const [i,v]of s.values.entries()){if(v===null){if(current.length)segments.push(current);current=[];continue;}current.push({x:left+(i+.5)*step,y:y(v,scale),v});}if(current.length)segments.push(current);
        for(const segment of segments){const d=segment.map((p,i)=>(i?'L ':'M ')+p.x+' '+p.y).join(' ');
          if(chart.kind==='area'&&segment.length>1)n('path',{d:d+' L '+segment.at(-1)!.x+' '+base+' L '+segment[0]!.x+' '+base+' Z',fill:s.color,'fill-opacity':.5,stroke:s.color,'stroke-width':1.5,'data-chart-area':'true'},undefined,group);
          else n('path',{d,stroke:s.color,'stroke-width':2,fill:'none','data-chart-line':'true'},undefined,group);
          if(segment.length===1)n('circle',{cx:segment[0]!.x,cy:segment[0]!.y,r:3,fill:s.color},undefined,group);
          if(chart.dataLabels&&names.length<=24)for(const p of segment)label(p.x,p.y-6,fmt(p.v),'middle',{'data-chart-value-label':'true'});
        }
      }
    }
    return box;
  }
  const renderedCells = new Map<string,RenderedCell>();
  const rowHeaders = new Map<number,HTMLDivElement>(), columnHeaders = new Map<number,HTMLDivElement>();
  const corner = make("div", "", "sheets-corner");
  corner.style.width = headerWidth + "px";
  corner.style.height = headerHeight + "px";
  layer.append(corner);
  const editor = make("input");
  editor.id = "sheets-cell-editor";
  editor.className = "sheets-cell-editor";
  editor.hidden = true;
  editor.dir = "auto";
  editor.spellcheck = false;
  editor.autocomplete = "off";
  layer.append(editor);
  const fillHandle=make('div','','sheet-fill-handle');fillHandle.id='sheet-fill-handle';fillHandle.title=t('sheetDragFill');fillHandle.hidden=true;fillHandle.setAttribute('aria-hidden','true');layer.append(fillHandle);
  const fillOutline=make('div','','sheet-fill-outline');fillOutline.hidden=true;layer.append(fillOutline);
  const bottom = make("div", "", "sheets-bottom");
  const sheetTabs = make("div", "", "sheet-tabs");
  sheetTabs.setAttribute('role','tablist');sheetTabs.setAttribute('aria-label',t('ribbonWorksheets'));
  const sheetSwitcher=make('select');sheetSwitcher.id='sheet-switcher';sheetSwitcher.className='sheet-switcher';sheetSwitcher.setAttribute('aria-label',t('sheetSwitcher'));sheetSwitcher.title=t('sheetSwitcher');
  for(const current of model.sheets){const option=make('option',current.name);option.value=current.id;sheetSwitcher.append(option);}
  sheetSwitcher.value=sheet.id;
  function rememberSheetView():void{
    if(state2.sheetId!==sheet.id)return;
    state2.sheetViews!.set(sheet.id,{row:state2.row,column:state2.column,anchorRow:state2.anchorRow,anchorColumn:state2.anchorColumn,scrollLeft:state2.scrollLeft,scrollTop:state2.scrollTop});
  }
  function switchSheet(id:string,focus:'tab'|'grid'|'picker'='tab'):boolean{
    if(id===sheet.id)return true;
    if(!model.sheets.some(s=>s.id===id)||host.composing()||!flush())return false;
    rememberSheetView();state2.sheetId=id;
    Object.assign(state2,state2.sheetViews!.get(id)??{row:1,column:1,anchorRow:1,anchorColumn:1,scrollLeft:0,scrollTop:0});
    host.render();queueMicrotask(()=>{
      if(!host.isCurrent()||state2.sheetId!==id)return;
      const workspace=document.querySelector<HTMLElement>('#sheets-workspace');
      const target=focus==='grid'?workspace?.querySelector<HTMLElement>('#sheets-scroll'):focus==='picker'?workspace?.querySelector<HTMLElement>('#sheet-switcher'):[...workspace?.querySelectorAll<HTMLButtonElement>('.sheet-tabs [data-sheet-id]')??[]].find(b=>b.dataset.sheetId===id);
      target?.focus({preventScroll:true});
    });return true;
  }
  sheetSwitcher.onchange=()=>{if(!switchSheet(sheetSwitcher.value,'picker'))sheetSwitcher.value=sheet.id;};
  for (const current of model.sheets) {
    const b = make('button',current.name);b.type='button';b.dataset.sheetId=current.id;b.title=current.name;
    b.setAttribute('role','tab');b.setAttribute('aria-selected',String(current.id===sheet.id));b.setAttribute('aria-controls','sheets-scroll');b.tabIndex=current.id===sheet.id?0:-1;
    b.onkeydown=event=>{
      if(!['ArrowLeft','ArrowRight','Home','End'].includes(event.key)||event.ctrlKey||event.metaKey||event.altKey)return;
      event.preventDefault();event.stopPropagation();
      const index=model.sheets.findIndex(s=>s.id===current.id),direction=document.documentElement.dir==='rtl'?-1:1;
      const next=event.key==='Home'?0:event.key==='End'?model.sheets.length-1:Math.max(0,Math.min(model.sheets.length-1,index+(event.key==='ArrowRight'?direction:-direction)));
      switchSheet(model.sheets[next]!.id);
    };
    b.onclick=()=>switchSheet(current.id);
    sheetTabs.append(b);
  }
  const add = button("sheetAdd", "sheet-add", () => {
    if(filterResult)throw new OfficeError("unsupported",t("dataClearFirst"));
    let number = model.sheets.length + 1;
    let name = "Sheet" + number;
    while (model.sheets.some((x) => x.name.toLowerCase() === name.toLowerCase())) name = "Sheet" + ++number;
    const id = crypto.randomUUID();
    state2.sheetId = id;
    state2.row = state2.column = state2.anchorRow = state2.anchorColumn = 1;
    state2.scrollTop = state2.scrollLeft = 0;
    changed(addSheet(host.snapshot(), name, id));
  });
  if(model.protection)add.disabled=true;
  bottom.append(sheetSwitcher,sheetTabs,add);
  root2.append(bottom);
  const status = make("div", "", "sheets-status");
  status.setAttribute("aria-live", "polite");
  const selectedSummary = make("span"), calcStatus = make("span");
  let selectionStatistics:SelectionStatistics|undefined;
  const statsButton=button('sheetStatistics','sheet-statistics-open',()=>{
    const stats=summarizeSelection(model,sheet.id,selectionRange(),state2.calculatedRevision===snapshot.revision?state2.calculation:undefined,filteredRows);
    const dialog=make('dialog','','writer-statistics-dialog');dialog.id='sheet-statistics-dialog';
    const title=make('h2',t('sheetStatistics'));title.id='sheet-statistics-title';dialog.setAttribute('aria-labelledby',title.id);dialog.append(title,make('p',rangeAddress(),'muted'));
    const table=make('table'),fmt=new Intl.NumberFormat(host.locale(),{maximumFractionDigits:10});
    for(const [key,label]of [['numericCount','sheetStatsNumeric'],['nonempty','sheetStatsNonempty'],['sum','sheetStatsSum'],['mean','sheetStatsMean'],['minimum','sheetStatsMin'],['maximum','sheetStatsMax'],['sampleDeviation','sheetStatsDeviation'],['pending','sheetStatsPending'],['errors','sheetStatsErrors']] as const){
      const row=make('tr'),heading=make('th',t(label)),value=stats[key];
      heading.scope='row';const td=make('td',value===undefined||!Number.isFinite(value)?'—':fmt.format(value));td.dataset.statistic=key;row.append(heading,td);table.append(row);
    }
    const close=button('close','sheet-statistics-close',()=>dialog.close(),false);dialog.append(table,close);dialog.addEventListener('close',()=>{dialog.remove();scroll.focus();},{once:true});root2.append(dialog);dialog.showModal();
  },false);
  status.append(statsButton);
  const recalcButton=button("sheetRecalculate", "sheet-recalculate", () => {
    state2.calculatedRevision = void 0;
    recalculate(host, state2, true);
    paint();
  }, false);
  recalcButton.setAttribute('aria-keyshortcuts','F9');
  status.append(selectedSummary, calcStatus, recalcButton, button("sheetCancelCalculation", "sheet-cancel-calculation", () => {
    releaseSheetCalculation();
    state2.calculationError = true;
    paint();
  }, false));
  if(filterResult){
    const filterStatus=make('span',t(sheet.autoFilter?'dataNativeFilterStatus':'dataFilterStatus',{shown:filterResult.matching,total:filterResult.total}),'sheet-filter-status');
    filterStatus.id='sheet-filter-status';status.append(filterStatus,button('dataClearFilter','sheet-filter-clear-status',clearFilter,!!host.readOnly&&!!sheet.autoFilter));
  }
  if(sheet.tables?.length){const info=make('span','','sheet-table-status');info.id='sheet-table-status';status.append(info);}
  root2.append(status, make("p", t(host.readOnly ? "sheetSourceProtected" : "sheetHelp"), "muted sheets-help"));
  let editing = false, formulaDirty = false, addressDirty = false, frame = 0, dragging = false, summaryKey = "", controlsKey = "";
  let argumentSessionActive=false,argumentCommitting=false;
  let argumentPicker:Parameters<FormulaArgumentSession['pickRange']>[0]|undefined;
  let suggestedSum:CellRange|undefined;
  let fillGesture:{pointerId:number;revision:number;seed:CellRange;expanded?:CellRange;point?:{x:number;y:number};frame?:number;axis?:'rows'|'columns';edgeSince?:number}|undefined;
  function fillBox(range:CellRange){
    const left=screenX(range.column)-scroll.scrollLeft,top=screenY(range.row)-scroll.scrollTop;
    const endRow=range.row+range.rowCount-1,endCol=range.column+range.columnCount-1;
    return {left,top,right:screenX(endCol)-scroll.scrollLeft+columns.size(endCol),bottom:screenY(endRow)-scroll.scrollTop+rows.size(endRow)};
  }
  function fillAllowed(range:CellRange){
    return !argumentSessionActive&&!host.readOnly&&!filterResult&&!editing&&!formulaDirty&&!host.composing()&&!partialSpill(range)&&!sheet.view?.rightToLeft&&range.rowCount*range.columnCount<=100000&&!sheet.merges.some(m=>m.row<range.row+range.rowCount&&range.row<m.row+m.rowCount&&m.column<range.column+range.columnCount&&range.column<m.column+m.columnCount)&&!sheet.tables?.some(t=>t.range.row<range.row+range.rowCount&&range.row<t.range.row+t.range.rowCount&&t.range.column<range.column+range.columnCount&&range.column<t.range.column+t.range.columnCount);
  }
  function paintFill(){
    const range=selectionRange(),box=fillBox(range);
    fillHandle.hidden=!!fillGesture||!fillAllowed(range)||box.right<headerWidth||box.right>scroll.clientWidth||box.bottom<headerHeight||box.bottom>scroll.clientHeight;
    if(!fillHandle.hidden){fillHandle.style.left=box.right-6+'px';fillHandle.style.top=box.bottom-6+'px';}
    const expanded=fillGesture?.expanded;
    fillOutline.hidden=!expanded;
    if(expanded){const b=fillBox(expanded);Object.assign(fillOutline.style,{left:Math.max(headerWidth,b.left)+'px',top:Math.max(headerHeight,b.top)+'px',width:Math.max(0,Math.min(scroll.clientWidth,b.right)-Math.max(headerWidth,b.left))+'px',height:Math.max(0,Math.min(scroll.clientHeight,b.bottom)-Math.max(headerHeight,b.top))+'px'});}
  }
  function cancelFill(){
    const gesture=fillGesture;fillGesture=undefined;if(gesture?.frame!==undefined)cancelAnimationFrame(gesture.frame);
    if(gesture&&scroll.hasPointerCapture(gesture.pointerId))scroll.releasePointerCapture(gesture.pointerId);paintFill();
  }
  function fillTarget(x:number,y:number):void{
    if(!fillGesture)return;
    const rect=scroll.getBoundingClientRect(),width=scroll.clientWidth,height=scroll.clientHeight;
    const px=Math.max(headerWidth+1,Math.min(width-2,x-rect.left)),py=Math.max(headerHeight+1,Math.min(height-2,y-rect.top));
    const fr=sheet.view?.frozenRows??0,fc=sheet.view?.frozenColumns??0;
    const hit=document.elementFromPoint(rect.left+px,rect.top+py)?.closest<HTMLElement>('[data-row][data-column]');
    const r=hit&&layer.contains(hit)?Number(hit.dataset.row):rows.at(py-headerHeight+(py-headerHeight<rows.start(fr+1)?0:scroll.scrollTop*displayRowScale)),c=hit&&layer.contains(hit)?Number(hit.dataset.column):columns.at(px-headerWidth+(px-headerWidth<columns.start(fc+1)?0:scroll.scrollLeft*displayColScale));
    const seed=fillGesture.seed,endRow=seed.row+seed.rowCount-1,endCol=seed.column+seed.columnCount-1;
    const dr=r<seed.row?r-seed.row:r>endRow?r-endRow:0,dc=c<seed.column?c-seed.column:c>endCol?c-endCol:0;
    if(!fillGesture.axis&&(dr||dc))fillGesture.axis=dr!==0&&Math.abs(dr)>=Math.abs(dc)?'rows':'columns';
    const next=fillGesture.axis==='rows'&&dr!==0?{...seed,row:Math.min(r,seed.row),rowCount:seed.rowCount+Math.abs(dr)}:fillGesture.axis==='columns'&&dc!==0?{...seed,column:Math.min(c,seed.column),columnCount:seed.columnCount+Math.abs(dc)}:undefined;
    fillGesture.expanded=next&&next.rowCount*next.columnCount<=100000?next:undefined;paintFill();
  }
  function animateFill():void{
    const g=fillGesture;if(!g?.point||g.frame!==undefined)return;
    g.frame=requestAnimationFrame(()=>{
      g.frame=undefined;if(fillGesture!==g||!scroll.isConnected||!host.isCurrent())return;
      if(g.revision!==host.snapshot().revision||host.composing()){cancelFill();return;}
      const rect=scroll.getBoundingClientRect(),x=g.point!.x-rect.left,y=g.point!.y-rect.top,edge=24;
      const speed=(v:number,min:number,max:number)=>v<min+edge?-Math.min(24,Math.max(2,(min+edge-v)/3)):v>max-edge?Math.min(24,Math.max(2,(v-max+edge)/3)):0;
      const dx=g.axis==='columns'?speed(x,headerWidth,scroll.clientWidth):0,dy=g.axis==='rows'?speed(y,headerHeight,scroll.clientHeight):0;
      if(!dx&&!dy){g.edgeSince=undefined;return;}
      g.edgeSince??=performance.now();if(performance.now()-g.edgeSince<180){animateFill();return;}
      if(dx||dy){const oldX=scroll.scrollLeft,oldY=scroll.scrollTop;scroll.scrollLeft+=dx;scroll.scrollTop+=dy;
        if(scroll.scrollLeft!==oldX||scroll.scrollTop!==oldY){state2.scrollLeft=scroll.scrollLeft;state2.scrollTop=scroll.scrollTop;paint();fillTarget(g.point!.x,g.point!.y);animateFill();}
      }
    });
  }
  const options = ():CellInputOptions => ({ mode: state2.inputMode, locale: host.locale(), dateSystem: model.dateSystem });
  const rangeAddress = () => {
    const range = selectionRange(), first = cellLabel(range.row, range.column);
    return range.rowCount === 1 && range.columnCount === 1 ? first : first + ":" + cellLabel(range.row + range.rowCount - 1, range.column + range.columnCount - 1);
  };
  const cellSource = () => {
    const spill=currentSpill(),sourceRow=spill?.anchor.row??state2.row,sourceColumn=spill?.anchor.column??state2.column;
    if(isHiddenFormula(sheet,sourceRow,sourceColumn))return '';
    const value = sheet.cells[`${sourceRow}:${sourceColumn}`]?.value;
    if (!value || value.kind === "blank") return "";
    if (value.kind === "string") return "'" + value.value;
    if (value.kind === "formula") {
      if (state2.inputMode === "regional") {
        try {
          return localizeFormula(value.source, host.locale());
        } catch {
          return value.source;
        }
      }
      return value.source;
    }
    if (value.kind === "number" && state2.inputMode === "regional") return regionalNumericSource(value.value,host.locale());
    return String(value.value);
  };
  const activeMerge = () => sheet.merges.find((m) => contains2(m, state2.row, state2.column));
  function applyInput(value:string, advance?:string):boolean {
    if (host.readOnly) return true;
    if(argumentSessionActive)return false;
    try {
      assertSpillAnchor();
      if(filteredRows?.has(state2.row))throw new OfficeError('unsupported',t('dataClearFirst'));
      const old=sheet.cells[state2.row+':'+state2.column],rule=validationAt(sheet,state2.row,state2.column);
      const inputHint=rule?.type==='date'?'date':rule?.type==='time'?'time':undefined;
      const unchanged=value===cellSource();
      const cell=unchanged?undefined:cellFromInput(value,{...options(),inputHint},old);
      if (cell && !executeCommand(setCells(host.snapshot(), sheet.id, [{ row: state2.row, column: state2.column, cell }]))) return false;
      editing = false;
      formulaDirty = false;
      editor.hidden = true;
      if (!unchanged) state2.calculatedRevision = void 0;
      if (advance) {
        if (advance === "Enter") state2.row = visibleRow(state2.row + (activeMerge()?.rowCount ?? 1));
        else state2.column = Math.max(1, Math.min(limits.columns, state2.column + (advance === "BackTab" ? -1 : activeMerge()?.columnCount ?? 1)));
        state2.anchorRow = state2.row;
        state2.anchorColumn = state2.column;
      }
      host.render();
      queueMicrotask(() => {
        if (host.isCurrent()) document.querySelector<HTMLElement>("#sheets-scroll")?.focus();
      });
      return true;
    } catch (error) {
      host.error(error);
      return false;
    }
  }
  function flush() {
    if (host.composing()||argumentSessionActive) return false;
    const input = editing ? editor : formulaDirty ? formula : void 0;
    if (!input) return true;
    const accepted = applyInput(input.value);
    if (!accepted) input.focus();
    return accepted;
  }
  state2.flush = flush;
  function updateEditControls():void{
    const pending=editing||formulaDirty;
    bar.classList.toggle('editing',pending);
    formulaAccept.disabled=!pending||formula.readOnly||host.composing()||argumentSessionActive;
    formulaCancel.disabled=!pending||host.composing()||argumentSessionActive;
  }
  function cancelInput():void{
    editing=false;formulaDirty=false;suggestedSum=undefined;editor.hidden=true;formula.value=cellSource();
    formulaAssistant.hide();scroll.focus({preventScroll:true});paint();
  }
  function beginEdit(initial?:string):void {
    if (host.readOnly||argumentSessionActive||filteredRows?.has(state2.row)||pivotOwns(sheet,state2.row,state2.column)||!canEditProtectedCell(sheet,state2.row,state2.column)||isHiddenFormula(sheet,state2.row,state2.column)) return;
    try{assertSpillAnchor();}catch(error){host.error(error);return;}
    suggestedSum=undefined;
    const source=initial??cellSource();
    if(initial===undefined&&/[\r\n]/.test(source)){
      // Reopening a multiline draft must not pass it through the single-line
      // cell input, which would silently normalize its saved line breaks.
      editing=false;formulaDirty=true;editor.hidden=true;formula.value=source;setFormulaExpanded(true);formula.focus();formula.select();updateEditControls();return;
    }
    editing = true;
    formulaDirty = false;
    editor.value = source;
    editor.hidden = false;
    editor.setAttribute("aria-label", cellLabel(state2.row, state2.column));
    positionEditor();
    editor.focus();
    formula.value=editor.value;updateEditControls();
    if (initial === void 0) editor.select();
    else editor.setSelectionRange(editor.value.length, editor.value.length);
  }
  function positionEditor() {
    const merge = activeMerge(), row = merge?.row ?? state2.row, col = merge?.column ?? state2.column;
    const x = screenX(col)-scroll.scrollLeft, y = screenY(row)-scroll.scrollTop;
    editor.style.left = x + "px";
    editor.style.top = y + "px";
    editor.style.width = Math.max(80, columns.start(col + (merge?.columnCount ?? 1)) - columns.start(col)) + "px";
    editor.style.height = Math.max(24, rows.start(row + (merge?.rowCount ?? 1)) - rows.start(row)) + "px";
  }
  function scrollToCell() {
    const top = rows.start(state2.row), left = columns.start(state2.column), height = scroll.clientHeight - headerHeight, width = scroll.clientWidth - headerWidth;
    const y = scroll.scrollTop * displayRowScale, x = scroll.scrollLeft * displayColScale;
    if (top < y) scroll.scrollTop = top / displayRowScale;
    else if (top + rows.size(state2.row) > y + height) scroll.scrollTop = (top + rows.size(state2.row) - height) / displayRowScale;
    if (left < x) scroll.scrollLeft = left / displayColScale;
    else if (left + columns.size(state2.column) > x + width) scroll.scrollLeft = (left + columns.size(state2.column) - width) / displayColScale;
    state2.scrollTop = scroll.scrollTop;
    state2.scrollLeft = scroll.scrollLeft;
  }
  function select(row:number, col:number, extend = false, ensure = true):void {
    state2.row = visibleRow(row,row<state2.row?-1:1);
    state2.column = Math.max(1, Math.min(col, limits.columns));
    const merged = sheet.merges.find((m) => contains2(m, state2.row, state2.column));
    if (merged) {
      state2.row = merged.row;
      state2.column = merged.column;
    }
    if (!extend) {
      state2.anchorRow = state2.row;
      state2.anchorColumn = state2.column;
    }
    if (ensure) scrollToCell();
    paint();
    if(argumentPicker){const r=selectionRange(),ref=(row:number,col:number)=>"$"+columnLabel(col)+"$"+row;argumentPicker.change("'"+sheet.name.replaceAll("'","''")+"'!"+ref(r.row,r.column)+(r.rowCount===1&&r.columnCount===1?"":":"+ref(r.row+r.rowCount-1,r.column+r.columnCount-1)));}
  }
  function screenX(col:number, offset = scroll.scrollLeft):number {
    const base = columns.start(col);
    const fixed = col <= (sheet.view?.frozenColumns ?? 0);
    return headerWidth + (fixed ? base + offset : base - offset * (displayColScale - 1));
  }
  function screenY(row:number, offset = scroll.scrollTop):number {
    const base = rows.start(row);
    const fixed = row <= (sheet.view?.frozenRows ?? 0);
    return headerHeight + (fixed ? base + offset : base - offset * (displayRowScale - 1));
  }
  // The workbook snapshot is immutable within this mount. A recycled cell
  // can retain its visual CSS only when the named and direct style match.
  const styleProbe=document.createElement('div');
  const namedCss=new Map<string|undefined,string>();
  const directCss=new WeakMap<object,Map<string|undefined,string>>();
  function visualCss(cell:CellSnapshot|undefined):string {
    const named=cell?.styleId,direct=cell?.style;
    let cache:Map<string|undefined,string>;
    if(direct){cache=directCss.get(direct)??new Map();directCss.set(direct,cache);}
    else cache=namedCss;
    const old=cache.get(named);if(old!==undefined)return old;
    const style={...model.defaultTextStyle,...(named?model.styles[named]?.properties:{}),...direct};
    const css=styleProbe.style;css.cssText='';
    css.fontFamily=style.fontFamily??"sans-serif";
    css.fontSize=Math.min(200,(style.fontSize??139700)/9525)+"px";
    css.fontWeight=style.bold?"700":"400";
    css.fontStyle=style.italic?"italic":"normal";
    css.textDecoration=style.underline?"underline":"none";
    css.color=style.color?styleColor(style.color):"var(--text)";
    if(style.fill)css.backgroundColor=styleColor(style.fill);
    if(style.alignment)css.textAlign=style.alignment;
    if(style.wrapText){css.whiteSpace="pre-wrap";css.overflowWrap="anywhere";}
    if(style.border)css.border=Math.max(.5,style.border.width/9525)+"px solid "+styleColor(style.border.color);
    if(style.borderEdges)for(const [side,property]of [['left','borderLeft'],['right','borderRight'],['top','borderTop'],['bottom','borderBottom']] as const){
      const edge=style.borderEdges[side];if(!edge)continue;
      const width=edge.line==='hair'?.5:edge.line==='double'?3:edge.line==='thick'?4:edge.line.startsWith('medium')?2.67:1;
      // CSS approximates dash-dot strokes; the actual XLSX line type
      // and color are retained in the semantic model on save.
      const line=edge.line==='double'?'double':edge.line==='dotted'?'dotted':/dash/i.test(edge.line)?'dashed':'solid';
      css[property]=width+'px '+line+' '+styleColor(edge.color);
    }
    if(style.diagonalBorder){
      const edge=style.diagonalBorder,c=styleColor(edge.color),width=edge.line==='hair'?.5:edge.line==='double'?3:edge.line==='thick'?4:edge.line.startsWith('medium')?2.67:1;
      // Trusted model paint only; SVG is generated locally and never sourced from the document.
      const dash=edge.line==='dotted'?'1 3':/dash/i.test(edge.line)?'5 3':'';
      const lines=(edge.up?'<path d="M0 100L100 0"/>':'')+(edge.down?'<path d="M0 0L100 100"/>':'');
      if(edge.color.kind==='rgba'){
        const svg='<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none"><g fill="none" stroke="'+c+'" stroke-width="'+width+'"'+(dash?' stroke-dasharray="'+dash+'"':'')+'>'+lines.replaceAll('/>',' vector-effect="non-scaling-stroke"/>')+'</g></svg>';
        css.backgroundImage='url("data:image/svg+xml,'+encodeURIComponent(svg)+'")';css.backgroundSize='100% 100%';css.backgroundRepeat='no-repeat';
      }else{const band=(direction:string)=>'linear-gradient('+direction+',transparent 49.5%,'+c+' 49.5%,'+c+' 50.5%,transparent 50.5%)';css.backgroundImage=[...(edge.up?[band('to bottom right')]:[]),...(edge.down?[band('to top right')]:[])].join(',');}
    }
    css.alignContent=style.verticalAlignment==="top"?"start":style.verticalAlignment==="center"?"center":"end";
    const result=css.cssText;cache.set(named,result);return result;
  }
  function paint() {
    if (!root2.isConnected) return;
    const scrollTop = scroll.scrollTop, scrollLeft = scroll.scrollLeft, height = scroll.clientHeight, width = scroll.clientWidth;
    if(sheet.charts?.length){
      const signature=String(state2.calculatedRevision)+':'+String(state2.calculation?.size);
      if(signature!==chartRevision){chartLayer.replaceChildren();chartNodes.clear();chartRevision=signature;}
      for(const [i,chart]of sheet.charts.entries()){
        const a=chart.anchor,x=screenX(a.column,scrollLeft)-scrollLeft+a.offsetX/9525,y=screenY(a.row,scrollTop)-scrollTop+a.offsetY/9525,w=a.width/9525,h=a.height/9525;
        let node=chartNodes.get(i);
        if(x+w<=0||y+h<=0||x>=width||y>=height){if(node){node.remove();chartNodes.delete(i);}continue;}
        if(!node){node=chartElement(chart,state2.calculatedRevision,i);chartNodes.set(i,node);chartLayer.append(node);}
        Object.assign(node.style,{left:x+'px',top:y+'px',width:w+'px',height:h+'px'});
      }
    }
    const y = scrollTop * displayRowScale, x = scrollLeft * displayColScale;
    const layerWidth=width+"px",layerHeight=height+"px";
    if(layer.style.width!==layerWidth)layer.style.width=layerWidth;
    if(layer.style.height!==layerHeight)layer.style.height=layerHeight;
    const frozenRows = sheet.view?.frozenRows ?? 0, frozenColumns = sheet.view?.frozenColumns ?? 0;
    const fixedRows = rows.visible(0, Math.min(height / 2, 200), 40).filter((r) => r <= frozenRows), fixedColumns = columns.visible(0, Math.min(width / 2, 400), 20).filter((c) => c <= frozenColumns);
    const visibleRows = [.../* @__PURE__ */ new Set([...fixedRows, ...rows.visible(y, height, 160)])].filter((r) => rows.size(r) > 0);
    const visibleColumns = [.../* @__PURE__ */ new Set([...fixedColumns, ...columns.visible(x, width, 60)])].filter((c) => columns.size(c) > 0);
    const fragment = document.createDocumentFragment(), range = selectionRange();
    const activeId = "sheet-cell-" + state2.row + "-" + state2.column;
    // First plan only unique visible anchors. This lets outgoing nodes be
    // rebound in place rather than creating a new DOM tree on fast scroll.
    const planned=new Map<string,{row:number;column:number;merge?:CellRange}>();
    const visibleMerges=sheet.merges.filter(m=>visibleRows.some(r=>r>=m.row&&r<m.row+m.rowCount)&&visibleColumns.some(c=>c>=m.column&&c<m.column+m.columnCount));
    for(const row of visibleRows)for(const column of visibleColumns){
      const merge=visibleMerges.find(m=>contains2(m,row,column)),r=merge?.row??row,c=merge?.column??column,key=r+":"+c;
      if(!planned.has(key))planned.set(key,{row:r,column:c,...(merge?{merge}:{})});
    }
    const recycled=new Set<RenderedCell>(),byColumn=new Map<number,RenderedCell[]>();
    for(const [key,rendered]of renderedCells)if(!planned.has(key)){
      renderedCells.delete(key);recycled.add(rendered);
      if(rendered.column!==undefined){let pool=byColumn.get(rendered.column);if(!pool){pool=[];byColumn.set(rendered.column,pool);}pool.push(rendered);}
    }
    // Reuse within the same column first: horizontal geometry and colindex
    // remain unchanged for the common vertical-scroll case.
    function takeCell(column:number):RenderedCell|undefined{
      const pool=byColumn.get(column);while(pool?.length){const cell=pool.shift()!;if(recycled.delete(cell))return cell;}
      const cell=recycled.values().next().value as RenderedCell|undefined;if(cell)recycled.delete(cell);return cell;
    }
    const locale=host.locale(),formatOptions={locale,dateSystem:model.dateSystem},currentRevision=state2.calculatedRevision;
    const rowPosition=new Map<number,number>(),columnPosition=new Map<number,number>();
    for(const row of visibleRows)rowPosition.set(row,screenY(row,scrollTop)-scrollTop);
    for(const col of visibleColumns)columnPosition.set(col,screenX(col,scrollLeft)-scrollLeft);
    const selectedSpill=currentSpill();
    for(const [key,{row,column,merge}]of planned){
      const cell=sheet.cells[key],needsFormula=cell?.value.kind==="formula",formulaKey=calculationKey(sheet.id,row,column),isOpaque=opaque.has(formulaKey),result=state2.calculation?.get(formulaKey);
      const spill=currentSpill(row,column),spillChild=!!spill&&(!!spill.rowOffset||!!spill.columnOffset);
      let rendered=renderedCells.get(key);const rebound=!rendered;
      if(!rendered){
        rendered=takeCell(column);
        if(!rendered){
          const node=make("div","","sheets-cell"),text=document.createTextNode("");
          node.append(text);node.setAttribute("role","gridcell");node.dir="auto";fragment.append(node);rendered={node,text};
        }
        renderedCells.set(key,rendered);
        const node=rendered.node,addressLabel=cellLabel(row,column);
        node.id="sheet-cell-"+row+"-"+column;
        if(rendered.row!==row){const value=String(row);node.dataset.row=value;node.setAttribute("aria-rowindex",value);rendered.row=row;}
        if(rendered.column!==column){const value=String(column);node.dataset.column=value;node.setAttribute("aria-colindex",value);rendered.column=column;}
        node.dataset.address=addressLabel;node.setAttribute("aria-label",addressLabel);
        if(merge){node.setAttribute("aria-rowspan",String(merge.rowCount));node.setAttribute("aria-colspan",String(merge.columnCount));}
        else if(node.hasAttribute("aria-rowspan")){node.removeAttribute("aria-rowspan");node.removeAttribute("aria-colspan");}
        // Reset geometry, style and transient classes on every different key.
        // Setting cssText clears an old background, border, wrap or alignment.
        if(!rendered.styleApplied||rendered.styleId!==cell?.styleId||rendered.directStyle!==cell?.style){
          node.style.cssText=visualCss(cell);
          rendered.styleId=cell?.styleId;rendered.directStyle=cell?.style;rendered.styleApplied=true;
        }
        const cellWidth=columns.start(column+(merge?.columnCount??1))-columns.start(column),cellHeight=rows.start(row+(merge?.rowCount??1))-rows.start(row);
        const w=cellWidth+"px",h=cellHeight+"px";
        if(node.style.width!==w)node.style.width=w;if(node.style.height!==h)node.style.height=h;
        node.classList.toggle("frozen",row<=frozenRows||column<=frozenColumns);
        node.classList.toggle("frozen-intersection",row<=frozenRows&&column<=frozenColumns);
        node.classList.toggle("no-grid",sheet.view?.showGridLines===false);
      }
      const current=rendered.node,left=(columnPosition.get(column)??(screenX(column,scrollLeft)-scrollLeft))+"px",top=(rowPosition.get(row)??(screenY(row,scrollTop)-scrollTop))+"px",selected2=String(contains2(range,row,column));
      if(sortedRules.length){
        const value=needsFormula||spill?(currentRevision===snapshot.revision&&result?.state==='valid'?result.value:undefined):cell?.value;
        const rule:DeepReadonly<ConditionalAppearance>|undefined=currentRevision===snapshot.revision?state2.conditional?.get(formulaKey):undefined;
        const base=visualCss(cell),signature=base+JSON.stringify(rule??null);
        if(rebound||rendered.conditionalSignature!==signature){
          styleProbe.style.cssText=base;
          current.style.backgroundColor=rule?.fill?styleColor(rule.fill):styleProbe.style.backgroundColor;
          current.style.color=rule?.hideValue?'transparent':rule?.color?styleColor(rule.color):styleProbe.style.color;
          current.style.fontWeight=rule?.bold!==undefined?rule.bold?'700':'400':styleProbe.style.fontWeight;
          current.style.fontStyle=rule?.italic!==undefined?rule.italic?'italic':'normal':styleProbe.style.fontStyle;
          current.style.textDecoration=rule?.underline!==undefined?rule.underline?'underline':'none':styleProbe.style.textDecoration;
          const bar=rule?.bar;
          current.style.backgroundImage=bar?'linear-gradient(to right,'+styleColor(bar.color).replace(/,1\)$/u,',0.42)')+' '+(bar.fraction*100)+'%, transparent '+(bar.fraction*100)+'%)'+(styleProbe.style.backgroundImage&&styleProbe.style.backgroundImage!=='none'?', '+styleProbe.style.backgroundImage:''):styleProbe.style.backgroundImage;
          if(bar)current.dataset.cfBar=String(bar.fraction);else delete current.dataset.cfBar;
          if(rule?.icon){
            const {set,index}=rule.icon,count=Number(set[0]),tone=index===0?'#c43b43':index===count-1?'#20834e':'#b78311';
            let glyph='●',color=tone;
            if(set.includes('Arrows')){glyph=count===3?['↓','→','↑'][index]!:count===4?['↓','↘','↗','↑'][index]!:['↓','↘','→','↗','↑'][index]!;if(set.includes('Gray'))color='#79818b';}
            else if(set.includes('Symbols'))glyph=['✕','!','✓'][index]!;
            else if(set.includes('Flags'))glyph='⚑';
            else if(set.includes('Signs'))glyph=['◆','▲','●'][index]!;
            else if(set.includes('Rating')){glyph=['▂','▄','▆','▇','█'][index+5-count]!;color='#7c8793';}
            else if(set.includes('Quarters')){glyph=['○','◔','◑','◕','●'][index]!;color='#66717d';}
            current.dataset.cfIcon=set+':'+index;current.style.setProperty('--cf-icon-glyph',JSON.stringify(glyph));current.style.setProperty('--cf-icon-color',color);
          }else{delete current.dataset.cfIcon;current.style.removeProperty('--cf-icon-glyph');current.style.removeProperty('--cf-icon-color');}
          rendered.conditionalSignature=signature;
        }
      }
      current.classList.toggle("sheet-autosum-reference",!!suggestedSum&&contains2(suggestedSum,row,column));
      const audit=state2.auditTrace,tracked=!!audit&&audit.revision===snapshot.revision&&audit.references.some(r=>r.sheetId===sheet.id&&contains2(r,row,column));
      current.classList.toggle('sheet-audit-precedent',tracked&&audit!.mode==='precedents');
      current.classList.toggle('sheet-audit-dependent',tracked&&audit!.mode==='dependents');

      const marked=!!spill&&!!selectedSpill&&spill.anchor.row===selectedSpill.anchor.row&&spill.anchor.column===selectedSpill.anchor.column;
      current.classList.toggle('sheet-spill-top',marked&&spill!.rowOffset===0);current.classList.toggle('sheet-spill-bottom',marked&&spill!.rowOffset===spill!.rows-1);current.classList.toggle('sheet-spill-left',marked&&spill!.columnOffset===0);current.classList.toggle('sheet-spill-right',marked&&spill!.columnOffset===spill!.columns-1);
      const ownedPivot=pivotOwns(sheet,row,column),locked=!canEditProtectedCell(sheet,row,column);current.setAttribute('aria-readonly',String(!!host.readOnly||spillChild||ownedPivot||locked));current.classList.toggle('sheet-protected-cell',locked);
      current.classList.toggle('sheet-pivot-cell',ownedPivot);current.classList.toggle('sheet-pivot-heading',ownedPivot&&!!sheet.pivot&&(row<sheet.pivot.output.row+(sheet.pivot.filterField!==undefined?2:0)+(sheet.pivot.columnField!==undefined?2:1)||row===sheet.pivot.output.row+sheet.pivot.output.rowCount-1));
      if(spill)current.dataset.spillAnchor=cellLabel(spill.anchor.row,spill.anchor.column);else delete current.dataset.spillAnchor;
      if(current.style.left!==left)current.style.left=left;
      if(current.style.top!==top)current.style.top=top;
      if(current.getAttribute("aria-selected")!==selected2)current.setAttribute("aria-selected",selected2);
      current.classList.toggle("active",row===state2.row&&column===state2.column);
      const actionableLink=currentRevision===snapshot.revision&&result?.state==='valid'&&!isHiddenFormula(sheet,row,column)?result.hyperlink:undefined;
      current.classList.toggle('sheet-formula-link',!!actionableLink);
      if(actionableLink)current.dataset.hyperlink=actionableLink.kind;else delete current.dataset.hyperlink;
      const table=sheet.tables?.find(t=>contains2(t.range,row,column)),header=!!table&&row===table.range.row;
      current.classList.toggle('sheet-native-table-header',header);
      current.classList.toggle('sheet-native-table-band',!!table&&!header&&!!table.style?.rowStripes&&(row-table.range.row)%2===1);
      current.classList.toggle('sheet-native-table-cell',!!table);
      if(rebound||rendered.result!==result||(needsFormula||isOpaque)&&rendered.revision!==currentRevision){
        if(current.title)current.title="";if(current.dataset.calculationState!==undefined)delete current.dataset.calculationState;
        let text:string;
        if(isOpaque){text=result?.value?formatCellValue(result.value,"General",formatOptions):"…";current.title=t("sheetUnsupported");current.dataset.calculationState="unsupported";}
        else if(needsFormula&&!result){text="…";current.title=t("sheetFormulaPending");current.dataset.calculationState="stale";}
        else{
          text=isHiddenFormula(sheet,row,column)&&!result?.value?'':formatCell(cell,result,formatOptions);
          if(result){current.dataset.calculationState=currentRevision===snapshot.revision?result.state:"stale";
            if(currentRevision!==snapshot.revision)current.title=t("sheetStale");
            else if(result.state!=="valid")current.title=t(result.state==="unsupported"?"sheetUnsupported":result.state==="stale"?"sheetStale":"sheetCalcError");
          }
        }
        if(actionableLink)current.title=t('sheetFollowLink');
        if(spill){const a=spill.anchor;current.title=spillChild?t('formulaSpillReadOnly',{address:cellLabel(a.row,a.column)}):t('formulaSpillRange',{range:cellLabel(a.row,a.column)+':'+cellLabel(a.row+spill.rows-1,a.column+spill.columns-1)});}
        if(cell?.richText?.length&&cell.value.kind==='string'){
          // The grid keeps scalar text for calculation/clipboard, and
          // projects only trusted model runs, not source XML or HTML.
          const fragment=document.createDocumentFragment();
          for(const run of cell.richText){
            const span=make('span',run.text,'sheets-rich-run'),s=run.style;
            if(s?.fontFamily)span.style.fontFamily=s.fontFamily;
            if(s?.fontSize!==undefined)span.style.fontSize=Math.min(200,s.fontSize/9525)+'px';
            if(s?.bold!==undefined)span.style.fontWeight=s.bold?'700':'400';
            if(s?.italic!==undefined)span.style.fontStyle=s.italic?'italic':'normal';
            if(s?.underline!==undefined)span.style.textDecoration=s.underline?'underline':'none';
            if(s?.color)span.style.color=styleColor(s.color);
            fragment.append(span);
          }
          current.replaceChildren(fragment);
        }else{
          if(rendered.text.parentNode!==current)current.replaceChildren(rendered.text);
          if(rendered.text.data!==text)rendered.text.data=text;
        }
        current.classList.toggle("number",cell?.value.kind==="number"||result?.value?.kind==="number");
        current.classList.toggle("cell-error",cell?.value.kind==="error"||result?.state==="error");
        rendered.result=result;rendered.revision=currentRevision;
      }
    }
    for(const rendered of recycled)rendered.node.remove();
    // Row/column headers are recycled independently of cell contents.
    const rowSet=new Set(visibleRows),columnSet=new Set(visibleColumns),freeRows:HTMLDivElement[]=[],freeColumns:HTMLDivElement[]=[];
    for(const [row,header]of rowHeaders)if(!rowSet.has(row)){rowHeaders.delete(row);freeRows.push(header);}
    for(const [column,header]of columnHeaders)if(!columnSet.has(column)){columnHeaders.delete(column);freeColumns.push(header);}
    for(const row of visibleRows){
      let header=rowHeaders.get(row);
      if(!header){header=freeRows.pop();if(!header){header=make("div","","sheets-row-header");header.style.width=headerWidth+"px";header.setAttribute("role","rowheader");fragment.append(header);}
        header.textContent=String(row);header.style.height=rows.size(row)+"px";header.dataset.headerRow=String(row);rowHeaders.set(row,header);}
      const left="0px",top=rowPosition.get(row)!+"px";
      if(header.style.left!==left)header.style.left=left;if(header.style.top!==top)header.style.top=top;
    }
    for(const column of visibleColumns){
      let header=columnHeaders.get(column);
      if(!header){header=freeColumns.pop();if(!header){header=make("div","","sheets-column-header");header.style.height=headerHeight+"px";header.setAttribute("role","columnheader");fragment.append(header);}
        header.textContent=columnLabel(column);header.style.width=columns.size(column)+"px";header.dataset.headerColumn=String(column);columnHeaders.set(column,header);}
      const top="0px",left=columnPosition.get(column)!+"px";
      if(header.style.top!==top)header.style.top=top;if(header.style.left!==left)header.style.left=left;
    }
    for(const node of [...freeRows,...freeColumns])node.remove();
    corner.style.left="0px";corner.style.top="0px";
    layer.append(fragment);
    if(planned.has(state2.row+":"+state2.column)){if(scroll.getAttribute("aria-activedescendant")!==activeId)scroll.setAttribute("aria-activedescendant",activeId);}
    else if(scroll.hasAttribute("aria-activedescendant"))scroll.removeAttribute("aria-activedescendant");
    const displayedRange=rangeAddress();
    if(!addressDirty&&address.value!==displayedRange)address.value=displayedRange;
    if(!argumentSessionActive&&!formulaDirty&&!editing){const source=cellSource();if(formula.value!==source)formula.value=source;}
    const spillChild=!!selectedSpill&&(!!selectedSpill.rowOffset||!!selectedSpill.columnOffset);
    const pivotSelected=pivotOwns(sheet,state2.row,state2.column),lockedSelection=!canEditProtectedCell(sheet,state2.row,state2.column),hiddenSource=isHiddenFormula(sheet,selectedSpill?.anchor.row??state2.row,selectedSpill?.anchor.column??state2.column);
    formula.readOnly=!!host.readOnly||spillChild||pivotSelected||lockedSelection||hiddenSource||argumentSessionActive;formula.classList.toggle('sheets-formula-spill',spillChild);
    formula.title=spillChild?t('formulaSpillReadOnly',{address:cellLabel(selectedSpill!.anchor.row,selectedSpill!.anchor.column)}):'';insertFunction.disabled=!!host.readOnly||spillChild||pivotSelected||lockedSelection||hiddenSource||argumentSessionActive;
    const validation=validationAt(sheet,state2.row,state2.column);
    dropdownButton.hidden=!(validation?.type==='list'&&validation.showDropdown&&!host.readOnly&&!spillChild&&!pivotSelected&&!lockedSelection&&!hiddenSource&&!argumentSessionActive);
    validationPrompt.hidden=!(validation?.showInputMessage&&(validation.promptTitle||validation.prompt));
    if(!validationPrompt.hidden){const message=[validation?.promptTitle,validation?.prompt].filter(Boolean).join(' — ');if(validationPrompt.textContent!==message)validationPrompt.textContent=message;}
    const tableStatus=root2.querySelector<HTMLElement>('#sheet-table-status');
    if(tableStatus){const table=activeTable();tableStatus.textContent=table?t('dataTableLabel')+' · '+table.name:'';tableStatus.hidden=!table;}
    const selectionKey = state2.row + ":" + state2.column;
    if (controlsKey !== selectionKey) {
      controlsKey = selectionKey;
      const style = currentStyle(), cell = sheet.cells[selectionKey];
      for (const [id, key] of [["sheet-bold", "bold"], ["sheet-italic", "italic"], ["sheet-underline", "underline"]] as const) root2.querySelector("#" + id)?.setAttribute("aria-pressed", String(Boolean(style[key])));
      family.value = style.fontFamily ?? model.defaultTextStyle.fontFamily ?? "Arial";
      fontSize.value = String((style.fontSize ?? model.defaultTextStyle.fontSize ?? 139700) / 12700);
      const fg = root2.querySelector<HTMLInputElement>("#sheet-text-color"), bg = root2.querySelector<HTMLInputElement>("#sheet-fill-color");
      if (fg) fg.value = colorHex(style.color, "#222735");
      if (bg) bg.value = colorHex(style.fill, "#ffffff");
      namedStyle.value=cell?.namedStyle??'Normal';
      custom.value = cell?.numberFormat ?? "General";
      if (!Array.from(formats.options).some((o) => o.value === custom.value)) {
        const option = make("option", custom.value);
        option.value = custom.value;
        formats.append(option);
      }
      formats.value = custom.value;
      const rh = root2.querySelector<HTMLInputElement>("#sheet-row-height"), cw = root2.querySelector<HTMLInputElement>("#sheet-column-width");
      if (rh) rh.value = String(Math.round((sheet.rows[state2.row]?.height ?? sheet.defaultGeometry?.rowHeight ?? 24 * 9525) / 9525));
      if (cw) cw.value = String(Math.round((sheet.columns[state2.column]?.width ?? sheet.defaultGeometry?.columnWidth ?? 104 * 9525) / 9525));
    }
    const summarySignature = displayedRange + ":" + state2.calculatedRevision;
    if (summarySignature !== summaryKey) {
      selectionStatistics=summarizeSelection(model,sheet.id,range,state2.calculatedRevision===snapshot.revision?state2.calculation:undefined,filteredRows);
      const fmt=new Intl.NumberFormat(host.locale(),{maximumFractionDigits:10}),stats=selectionStatistics;
      selectedSummary.textContent=t("sheetPosition",{address:displayedRange})+" · "+t("sheetSelectionSummary",{count:fmt.format(stats.numericCount),sum:Number.isFinite(stats.sum)?fmt.format(stats.sum):'—'})+(stats.mean!==undefined&&Number.isFinite(stats.mean)?" · "+t('sheetStatsMean')+": "+fmt.format(stats.mean):"");
      summaryKey = summarySignature;
    }
    const statusText=t(host.readOnly&&opaque.size?"sheetUnsupported":state2.calculating?"sheetCalculating":state2.calculationError?"sheetCalcError":"sheetCalculated")+(currentRevision===snapshot.revision&&state2.conditionalIncomplete?' · '+t('sheetConditionalPartial'):'');
    if(calcStatus.textContent!==statusText)calcStatus.textContent=statusText;
    const revision=String(state2.calculatedRevision??-1),calculating=String(Boolean(state2.calculating));
    if(state2.calculationTransport){root2.dataset.calcTransport=state2.calculationTransport.kind;root2.dataset.calcChangedCells=String(state2.calculationTransport.changedCells);}
    if(root2.dataset.calculatedRevision!==revision)root2.dataset.calculatedRevision=revision;
    if(root2.dataset.calculating!==calculating)root2.dataset.calculating=calculating;
    if (editing&&!argumentPicker) positionEditor();
    updateEditControls();rememberSheetView();
    paintFill();
  }
  function schedule() {
    if (frame) return;
    frame = requestAnimationFrame(() => {
      frame = 0;
      paint();
    });
  }
  scroll.onscroll = () => {
    state2.scrollTop = scroll.scrollTop;
    state2.scrollLeft = scroll.scrollLeft;
    rememberSheetView();schedule();
  };
  const followLink=(row:number,column:number):boolean=>{
    if(!host.isCurrent()||host.snapshot().revision!==snapshot.revision||state2.calculatedRevision!==snapshot.revision||isHiddenFormula(sheet,row,column))return false;
    const result=state2.calculation?.get(calculationKey(sheet.id,row,column)),target=result?.state==='valid'?result.hyperlink:undefined;
    if(!target)return false;
    if(target.kind==='web'){
      if(!host.openWebLink)return false;
      host.openWebLink(target.url);return true;
    }
    if(target.row>limits.rows||target.column>limits.columns)throw new OfficeError('limit','Link target exceeds workbook format limits');
    const destination=model.sheets.find(s=>s.id===target.sheetId);if(!destination)return false;
    if(destination.rows[target.row]?.hidden||destination.columns[target.column]?.hidden)throw new OfficeError('unsupported',t('dataClearFirst'));
    if(target.sheetId===sheet.id){state2.navigate?.(target.row,target.column,target.row,target.column,true);return true;}
    const filter=destination.autoFilter??state2.filters?.get(destination.id);
    if(filter&&filterDataRows(snapshot,destination.id,filter).hidden.has(target.row))throw new OfficeError('unsupported',t('dataClearFirst'));
    state2.sheetId=target.sheetId;state2.row=state2.anchorRow=target.row;state2.column=state2.anchorColumn=target.column;
    state2.scrollTop=state2.scrollLeft=0;state2.auditNavigate={sheetId:target.sheetId,row:target.row,column:target.column};host.render();return true;
  };
  scroll.onpointerdown = (event) => {
    if (event.button!==0||event.target === editor || host.composing()) return;
    if(argumentPicker){const node=event.target instanceof Element?event.target.closest<HTMLElement>('[data-row],[data-header-row],[data-header-column]'):null;if(!node)return;event.preventDefault();event.stopPropagation();scroll.focus();dragging=true;
      if(node.dataset.headerRow){select(Number(node.dataset.headerRow),1,false,false);select(Number(node.dataset.headerRow),limits.columns,true,false);dragging=false;}
      else if(node.dataset.headerColumn){select(1,Number(node.dataset.headerColumn),false,false);select(limits.rows,Number(node.dataset.headerColumn),true,false);dragging=false;}
      else select(Number(node.dataset.row),Number(node.dataset.column),event.shiftKey,false);return;}
    if(event.target===fillHandle){
      const seed=selectionRange();if(!fillAllowed(seed))return;
      event.preventDefault();scroll.focus();fillGesture={pointerId:event.pointerId,revision:host.snapshot().revision,seed};scroll.setPointerCapture(event.pointerId);paintFill();return;
    }
    if (!flush()) {
      event.preventDefault();
      return;
    }
    const node = (event.target instanceof Element ? event.target.closest<HTMLElement>("[data-row],[data-header-row],[data-header-column]") : null);
    if (!node) return;
    if((event.ctrlKey||event.metaKey)&&!event.shiftKey&&node.dataset.row&&node.dataset.column){
      try{if(followLink(Number(node.dataset.row),Number(node.dataset.column))){event.preventDefault();event.stopPropagation();return;}}
      catch(e){event.preventDefault();host.error(e);return;}
    }
    event.preventDefault();
    scroll.focus();
    dragging = true;
    if (node.dataset.headerRow) {
      select(Number(node.dataset.headerRow), 1, false, false);
      state2.column = limits.columns;
      paint();
      dragging = false;
    } else if (node.dataset.headerColumn) {
      select(1, Number(node.dataset.headerColumn), false, false);
      state2.row = limits.rows;
      paint();
      dragging = false;
    } else select(Number(node.dataset.row), Number(node.dataset.column), event.shiftKey, false);
  };
  scroll.onpointermove = (event) => {
    if(fillGesture&&fillGesture.pointerId===event.pointerId){
      fillGesture.point={x:event.clientX,y:event.clientY};fillTarget(event.clientX,event.clientY);animateFill();return;
    }
    if (!dragging || !event.buttons) return;
    const node = (event.target instanceof Element ? event.target.closest<HTMLElement>("[data-row]") : null);
    if (node) select(Number(node.dataset.row), Number(node.dataset.column), true, false);
  };
  scroll.onpointerup = event => {
    dragging=false;
    if(fillGesture&&fillGesture.pointerId===event.pointerId){
      const gesture=fillGesture;cancelFill();
      if(!gesture.expanded)return;
      guard(()=>{
        if(host.snapshot().revision!==gesture.revision)throw new OfficeError('conflict','Worksheet changed during fill');
        const expanded=gesture.expanded!,seed=gesture.seed;
        // Preview validation runs before asking for overwrite permission.
        const candidate=extendCellFill(host.snapshot(),sheet.id,seed,expanded,true);
        let occupied=0;
        for(let r=expanded.row;r<expanded.row+expanded.rowCount;r++)for(let c=expanded.column;c<expanded.column+expanded.columnCount;c++){if(contains2(seed,r,c))continue;const cell=sheet.cells[r+':'+c];if(cell&&cell.value.kind!=='blank')occupied++;}
        const commit=()=>{
          if(!host.isCurrent()||host.snapshot().revision!==gesture.revision)throw new OfficeError('conflict','Worksheet changed during fill');
          if(executeCommand(candidate)){state2.calculatedRevision=undefined;state2.anchorRow=expanded.row;state2.anchorColumn=expanded.column;state2.row=expanded.row+expanded.rowCount-1;state2.column=expanded.column+expanded.columnCount-1;host.render();}
        };
        if(!occupied){commit();return;}
        const dialog=make('dialog');dialog.id='sheet-fill-overwrite-dialog';
        const cancel=make('button',t('cancel')),confirm=make('button',t('sheetFillOverwrite'));
        cancel.type=confirm.type='button';cancel.id='sheet-fill-overwrite-cancel';confirm.id='sheet-fill-overwrite-confirm';
        dialog.append(make('h2',t('sheetFillOverwrite')),make('p',t('sheetFillOverwriteNote')+' ('+String(occupied)+')'),cancel,confirm);
        let finished=false;
        const finish=()=>{
          if(finished)return;finished=true;
          // close is dispatched later: restore focus in this action, before
          // another field can receive focus, never from the queued event.
          dialog.close();dialog.remove();if(scroll.isConnected)scroll.focus({preventScroll:true});
        };
        cancel.onclick=finish;confirm.onclick=()=>guard(()=>{commit();finish();});
        dialog.addEventListener('cancel',event=>{event.preventDefault();finish();});
        dialog.addEventListener('close',()=>dialog.remove(),{once:true});root2.append(dialog);dialog.showModal();cancel.focus();
      });
    }
  };
  scroll.onpointercancel=()=>{dragging=false;cancelFill();};
  scroll.onlostpointercapture=()=>{if(fillGesture)cancelFill();};
  scroll.onpointerleave = () => {
    dragging = false;
  };
  function showSheetContext(position:{x:number;y:number},axis?:'rows'|'columns'){
    if(host.composing()||!flush()||!root2.isConnected)return;
    const commands:ContextCommand[]=axis==='rows'?[{id:'sheet-insert-rows'},{id:'sheet-delete-rows'},{id:'sheet-hide-rows',separator:true},{id:'sheet-unhide-rows'}]:axis==='columns'?[{id:'sheet-insert-columns'},{id:'sheet-delete-columns'},{id:'sheet-hide-columns',separator:true},{id:'sheet-unhide-columns'}]:[
      {id:'sheet-paste-special'},{id:'sheet-clear',separator:true},{id:'sheet-fill-down'},{id:'sheet-fill-right'},{id:'sheet-fill-series'},{id:'sheet-autosum'},
      {id:'sheet-bold',quick:true},{id:'sheet-italic',quick:true},{id:'sheet-underline',quick:true},{id:'sheet-merge'},{id:'sheet-unmerge'},
      {id:'sheet-insert-rows',separator:true},{id:'sheet-delete-rows'},{id:'sheet-insert-columns'},{id:'sheet-delete-columns'}
    ];
    openOfficeContextMenu(root2,scroll,position,commands,t('officeContextMenu'));
  }
  scroll.oncontextmenu=event=>{
    if(event.target===editor||host.composing())return;event.preventDefault();guard(()=>{
      if(!root2.isConnected)return;
      const target=(event.target as HTMLElement).closest<HTMLElement>('[data-row],[data-header-row],[data-header-column]');
      if(!target)return;
      let axis:'rows'|'columns'|undefined;
      if(target.dataset.headerRow){select(Number(target.dataset.headerRow),1,false,false);state2.column=limits.columns;paint();axis='rows';}
      else if(target.dataset.headerColumn){select(1,Number(target.dataset.headerColumn),false,false);state2.row=limits.rows;paint();axis='columns';}
      else{const r=Number(target.dataset.row),c=Number(target.dataset.column);if(!contains2(selectionRange(),r,c))select(r,c,false,false);}
      showSheetContext({x:event.clientX,y:event.clientY},axis);
    });
  };
  scroll.ondblclick = (event) => {
    if(argumentPicker)return;
    const node = (event.target instanceof Element ? event.target.closest<HTMLElement>("[data-row]") : null);
    if (node) beginEdit();
  };
  const move = (key:string, extend = false) => {
    const merge = activeMerge();
    let row = state2.row, column = state2.column;
    if (sheet.view?.rightToLeft && key === "ArrowLeft") key = "ArrowRight";
    else if (sheet.view?.rightToLeft && key === "ArrowRight") key = "ArrowLeft";
    if (key === "ArrowDown" || key === "Enter") row += merge?.rowCount ?? 1;
    else if (key === "ArrowUp") row--;
    else if (key === "ArrowRight" || key === "Tab") column += merge?.columnCount ?? 1;
    else if (key === "ArrowLeft") column--;
    else if (key === "Home") column = 1;
    else if (key === "PageDown") row += Math.max(1, Math.floor(scroll.clientHeight / 24) - 2);
    else if (key === "PageUp") row -= Math.max(1, Math.floor(scroll.clientHeight / 24) - 2);
    const findVisible=(index:number,axis:'rows'|'columns',step:number)=>{
      const max=axis==='rows'?limits.rows:limits.columns,dims=axis==='rows'?sheet.rows:sheet.columns;
      let n=Math.max(1,Math.min(max,index));while(n>=1&&n<=max&&(dims[n]?.hidden||axis==='rows'&&filteredRows?.has(n)))n+=step;
      if(n<1||n>max){n=Math.max(1,Math.min(max,index));while(n>=1&&n<=max&&(dims[n]?.hidden||axis==='rows'&&filteredRows?.has(n)))n-=step;}
      return Math.max(1,Math.min(max,n));
    };
    row=findVisible(row,'rows',row<state2.row?-1:1);column=findVisible(column,'columns',column<state2.column?-1:1);
    select(row, column, extend);
  };
  const clear = () => {
    if(partialSpill(selectionRange())){assertSpillAnchor();throw new OfficeError('unsupported',t('formulaSpillReadOnly',{address:cellLabel(currentSpill()?.anchor.row??state2.row,currentSpill()?.anchor.column??state2.column)}));}
    changed(clearCells(host.snapshot(), sheet.id, selectionRange()));
  };
  root2.addEventListener('keydown',event=>{
    if(!event.ctrlKey||event.altKey||event.metaKey||event.shiftKey||!['PageUp','PageDown'].includes(event.key)||host.composing()||event.isComposing||event.target instanceof Element&&event.target.closest('dialog'))return;
    event.preventDefault();event.stopPropagation();
    if(argumentSessionActive)return;
    const index=model.sheets.findIndex(s=>s.id===sheet.id),next=index+(event.key==='PageDown'?1:-1);
    if(next>=0&&next<model.sheets.length)switchSheet(model.sheets[next]!.id,'grid');
  },true);
  scroll.onkeydown = (event) => {
    if (event.target === editor || host.composing() || event.isComposing || root2.querySelector('.office-context-menu')) return;
    if(argumentPicker){event.preventDefault();event.stopPropagation();if(event.key==='Escape')argumentPicker.cancel();else if(event.key==='Enter')argumentPicker.finish();else if(['ArrowDown','ArrowUp','ArrowLeft','ArrowRight','Home','PageDown','PageUp','Tab'].includes(event.key))move(event.shiftKey&&event.key==='Tab'?'ArrowLeft':event.key,event.shiftKey&&event.key!=='Tab');return;}
    if(fillGesture&&event.key==='Escape'){event.preventDefault();cancelFill();return;}
    if(event.key==='F9'&&!event.shiftKey&&!event.altKey&&!event.ctrlKey&&!event.metaKey&&!editing&&!formulaDirty&&!addressDirty){event.preventDefault();event.stopPropagation();recalcButton.click();return;}
    if(event.shiftKey&&event.key==='F3'&&!host.readOnly){event.preventDefault();guard(()=>formulaAssistant.openLibrary(formula));return;}
    if((event.ctrlKey||event.metaKey)&&event.key==='Enter'&&!event.shiftKey&&!event.altKey&&!editing&&!formulaDirty&&!addressDirty){
      try{if(followLink(state2.row,state2.column)){event.preventDefault();event.stopPropagation();return;}}
      catch(e){event.preventDefault();host.error(e);return;}
    }
    if(contextMenuShortcut(event)){event.preventDefault();event.stopPropagation();showSheetContext(contextAnchor(scroll));return;}
    if((event.altKey||event.metaKey)&&event.code==='Equal'&&!event.ctrlKey&&!event.shiftKey&&!host.readOnly&&!filterResult){event.preventDefault();autoSum.click();return;}
    if (event.ctrlKey || event.metaKey) {
      const key=event.key.toLowerCase();
      if(!host.readOnly&&!event.shiftKey&&(key==='d'||key==='r')){
        event.preventDefault();guard(()=>changed(fillCells(host.snapshot(),sheet.id,selectionRange(),key==='d'?'down':'right')));return;
      }
      if(!host.readOnly&&event.shiftKey&&key==='v'&&sameCopy()&&!filterResult){event.preventDefault();pasteSpecial.click();return;}
      if (event.key.toLowerCase() === "a") {
        event.preventDefault();
        state2.anchorRow = state2.anchorColumn = 1;
        state2.row = limits.rows;
        state2.column = limits.columns;
        paint();
      }
      return;
    }
    if (["ArrowDown", "ArrowUp", "ArrowLeft", "ArrowRight", "Home", "PageDown", "PageUp", "Tab", "Enter"].includes(event.key)) {
      event.preventDefault();
      move(event.shiftKey && event.key === "Tab" ? "ArrowLeft" : event.key, event.shiftKey && event.key !== "Tab");
    } else if (event.key === "F2") {
      event.preventDefault();
      beginEdit();
    } else if (event.key === "Delete" || event.key === "Backspace") {
      event.preventDefault();
      guard(clear);
    } else if (event.key.length === 1 && !event.altKey) {
      event.preventDefault();
      beginEdit(event.key);
    }
  };
  for (const input of [editor, formula]) {
    input.addEventListener("compositionstart", () => {host.setComposing(true);updateEditControls();});
    input.addEventListener("compositionend", () => {
      host.setComposing(false);
      if (input === formula) formulaDirty = true;
      updateEditControls();
    });
    input.onkeydown = (event) => {
      if (event.isComposing || host.composing()) return;
      if(input===formula&&(event.ctrlKey||event.metaKey)&&event.shiftKey&&!event.altKey&&event.key.toLowerCase()==='u'){
        event.preventDefault();event.stopPropagation();setFormulaExpanded(!state2.formulaExpanded);formulaAssistant.update(formula);return;
      }
      if(input===formula&&event.key==='Enter'&&event.altKey&&!event.ctrlKey&&!event.metaKey&&!formula.readOnly){
        event.preventDefault();event.stopPropagation();formula.setRangeText('\n',formula.selectionStart,formula.selectionEnd,'end');setFormulaExpanded(true);formula.dispatchEvent(new Event('input',{bubbles:true}));return;
      }
      if(formulaAssistant.keydown(input,event))return;
      if (event.key === "Escape") {
        event.preventDefault();
        cancelInput();
      } else if (event.key === "Enter" || event.key === "Tab") {
        event.preventDefault();
        applyInput(input.value, input === editor ? event.key === "Tab" && event.shiftKey ? "BackTab" : event.key : void 0);
      }
    };
    input.onblur = (event) => {
      if (host.composing()) return;
      if (event.relatedTarget instanceof Node && root2.contains(event.relatedTarget)) return;
      if (input === editor && editing) flush();
      else if (input === formula && formulaDirty) flush();
    };
  }
  formula.onfocus=()=>{
    // The multiline bar becomes the single draft owner when entering it from F2.
    // HTMLInputElement normalizes line breaks, so never route multiline drafts
    // back through the one-line cell editor.
    if(editing){formula.value=editor.value;editing=false;formulaDirty=true;editor.hidden=true;updateEditControls();}
  };
  formula.oninput = () => {
    formulaDirty = true;
    // Preserve ordinary F2/bar draft mirroring, but the bar remains the
    // authority for multiline text because input.value strips line breaks.
    if(!/[\r\n]/.test(formula.value))editor.value=formula.value;
    updateEditControls();
  };
  editor.oninput = () => {
    formula.value = editor.value;
    updateEditControls();
    if(suggestedSum){suggestedSum=undefined;paint();}
  };
  function beginArguments():FormulaArgumentSession{
    assertSpillAnchor();if(argumentSessionActive)throw new OfficeError('conflict','A formula argument session is already active');
    const target={row:state2.row,column:state2.column,anchorRow:state2.anchorRow,anchorColumn:state2.anchorColumn,scrollTop:scroll.scrollTop,scrollLeft:scroll.scrollLeft};
    const draft={formula:formula.value,editor:editor.value,editing,formulaDirty,hidden:editor.hidden};const revision=snapshot.revision;
    const previews=createFormulaPreview({document:model,revision,sheetId:sheet.id,row:target.row,column:target.column,mode:state2.inputMode,locale:host.locale(),maxRows:limits.rows,maxColumns:limits.columns});
    let closed=false,stopPicking:(()=>void)|undefined;argumentSessionActive=true;
    const restoreSelection=()=>{Object.assign(state2,target);scroll.scrollTop=target.scrollTop;scroll.scrollLeft=target.scrollLeft;};
    return {
      preview:request=>previews.preview(request),
      commit:source=>{
        if(closed||!host.isCurrent()||host.snapshot().revision!==revision){host.error(new OfficeError('conflict','Workbook changed while editing formula arguments'));return false;}
        try{const old=sheet.cells[target.row+':'+target.column],cell=cellFromInput(source,options(),old);if(cell.value.kind!=='formula')throw new OfficeError('invalid',t('sheetInputInvalid'));
          argumentCommitting=true;const ok=executeCommand(setCells(host.snapshot(),sheet.id,[{row:target.row,column:target.column,cell}]));if(!ok)return false;
          editing=formulaDirty=false;editor.hidden=true;restoreSelection();state2.calculatedRevision=undefined;host.render();return true;
        }catch(error){host.error(error);return false;}finally{argumentCommitting=false;}
      },
      pickRange:callbacks=>{
        stopPicking?.();if(closed)return()=>{};argumentPicker=callbacks;const hidden=editor.hidden;editor.hidden=true;root2.classList.add('sheets-picking-formula-range');scroll.focus({preventScroll:true});paint();
        let stopped=false;const stop=()=>{if(stopped)return;stopped=true;if(argumentPicker===callbacks)argumentPicker=undefined;dragging=false;root2.classList.remove('sheets-picking-formula-range');restoreSelection();editor.hidden=hidden;if(root2.isConnected)paint();};stopPicking=stop;return stop;
      },
      close:(committed,disposed=false)=>{
        if(closed)return;closed=true;stopPicking?.();previews.close();argumentSessionActive=false;
        if(!committed&&!disposed&&root2.isConnected){restoreSelection();formula.value=draft.formula;editor.value=draft.editor;editing=draft.editing;formulaDirty=draft.formulaDirty;editor.hidden=draft.hidden;paint();}
      }
    };
  }
  const formulaAssistant=installFormulaAssistance({root:root2,inputs:[formula,editor],format:host.format,t,options:()=>({mode:state2.inputMode,locale:host.locale()}),composing:()=>host.composing(),beginArguments});
  insertFunction.onpointerdown=event=>event.preventDefault();
  insertFunction.onmousedown=event=>event.preventDefault();
  insertFunction.onclick=()=>{const input=document.activeElement===editor?editor:formula;if(document.activeElement!==input)input.setSelectionRange(input.value.length,input.value.length);formulaAssistant.openLibrary(input);};
  // The address bar has independent draft input. Worker replies and resize/scroll
  // repaints must not replace it before the user confirms navigation.
  state2.navigate = (row, column, endRow, endColumn, focusGrid) => {
    if (!root2.isConnected || !host.isCurrent()) return;
    if(row===endRow&&filteredRows?.has(row))throw new OfficeError("unsupported",t("dataClearFirst"));
    addressDirty = false;
    select(row, column, false);
    select(endRow, endColumn, true);
    if (focusGrid) scroll.focus();
  };
  function commitAddress(focusGrid:boolean):void {
    if (!addressDirty && address.value === rangeAddress()) { if(focusGrid) scroll.focus(); return; }
    // Capture the target before flush(), which can synchronously remount the grid.
    const target=address.value.trim();
    try {
      const match = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)(?::\$?([A-Za-z]{1,3})\$?([1-9][0-9]*))?$/.exec(target);
      if (!match) throw new OfficeError("invalid", t("sheetInputInvalid"));
      const col = (value:string) => [...value.toUpperCase()].reduce((n, character) => n * 26 + character.charCodeAt(0) - 64, 0);
      const row=Number(match[2]), column=col(match[1]), endRow=Number(match[4]??match[2]), endColumn=col(match[3]??match[1]);
      if (Math.max(row,endRow)>limits.rows || Math.max(column,endColumn)>limits.columns) throw new OfficeError("limit", "Selection exceeds workbook format limits");
      if (!flush()) return;
      addressDirty=false;
      // Dispatch to the live workspace, not a detached DOM captured before flush.
      state2.navigate?.(row,column,endRow,endColumn,focusGrid);
    } catch(error) { host.error(error); }
  }
  address.oninput = () => { addressDirty=true; };
  address.onchange = () => commitAddress(false);
  address.onkeydown = (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      commitAddress(true);
    } else if (event.key === "Escape") {
      event.preventDefault();
      addressDirty=false;
      address.value = rangeAddress();
      scroll.focus();
    }
  };
  scroll.oncopy = (event) => {
    if (editing || argumentSessionActive || !event.clipboardData) return;
    guard(() => {
      const range = selectionRange();
      let clipboardModel:WorkbookSnapshot = model;
      if (host.readOnly && opaque.size) {
        const cached2:Record<string,CellSnapshot> = {};
        for (const key of opaque) {
          if (!key.startsWith(sheet.id + "!")) continue;
          const value = state2.calculation?.get(key)?.value;
          if (value) cached2[key.slice(sheet.id.length + 1)] = { value };
        }
        clipboardModel = { ...clipboardModel, sheets: clipboardModel.sheets.map((s) => s.id === sheet.id ? { ...s, cells: { ...s.cells, ...cached2 } } : s) };
      }
      const values = exportTsv(clipboardModel, sheet.id, range, { excludedRows:filteredRows, calculation: { cells: state2.calculation ?? /* @__PURE__ */ new Map(), computedCells: 0, steps: 0, get: (sid, r, c) => {
        const value = clipboardModel.sheets.find((x) => x.id === sid)?.cells[`${r}:${c}`]?.value;
        const result=state2.calculation?.get(calculationKey(sid,r,c));return value?.kind==='formula'||result?.spill?state2.calculatedRevision===snapshot.revision?result??{state:'stale'}:{state:'stale'}:{state:'valid',value:value??{kind:'blank'}};
      } } });
      event.clipboardData!.setData("text/plain", values);
      if(filterResult||partialSpill(range)||hiddenFormulas)copied=undefined;
      else{
        const nonce = crypto.randomUUID();
        copied = { nonce, documentId: model.documentId, contentId: snapshot.contentId, sheetId: sheet.id, range };
        event.clipboardData!.setData("application/x-office-ex-sheets-range", nonce);
      }
      pasteSpecial.disabled=!!host.readOnly||!sameCopy()||!!filterResult;
      event.preventDefault();
    });
  };
  scroll.onpaste = (event) => {
    if (editing || argumentSessionActive || host.readOnly || !event.clipboardData) return;
    event.preventDefault();
    guard(() => {
      if(filterResult)throw new OfficeError("unsupported",t("dataClearFirst"));
      const marker = event.clipboardData!.getData("application/x-office-ex-sheets-range");
      if (copied && marker === copied.nonce && copied.documentId === model.documentId && copied.contentId === host.snapshot().contentId) changed(copyCells(host.snapshot(), copied.sheetId, copied.range, sheet.id, state2.row, state2.column));
      else changed(pasteTsv(host.snapshot(), sheet.id, state2.row, state2.column, event.clipboardData!.getData("text/plain"), options()));
    });
  };
  const onCalculation = () => {
    if (root2.isConnected && host.isCurrent()) paint();
  };
  state2.onCalculation=onCalculation;
  const observer = new ResizeObserver(() => {
    if (!root2.isConnected) {
      observer.disconnect();
      return;
    }
    schedule();
  });
  observer.observe(scroll);
  const navigate=state2.navigate;
  registerWorkspaceCleanup(root2,()=>{
    observer.disconnect();if(frame)cancelAnimationFrame(frame);frame=0;
    if(fillGesture?.frame!==undefined)cancelAnimationFrame(fillGesture.frame);fillGesture=undefined;
    formulaAssistant.dispose();
    if(state2.onCalculation===onCalculation)delete state2.onCalculation;
    if(state2.flush===flush)delete state2.flush;
    if(state2.navigate===navigate)delete state2.navigate;
  });
  queueMicrotask(() => {
    if (!root2.isConnected) return;
    scroll.scrollTop = state2.scrollTop;
    scroll.scrollLeft = state2.scrollLeft;
    recalculate(host, state2);
    paint();
    const activeTab=[...sheetTabs.querySelectorAll<HTMLElement>('[data-sheet-id]')].find(tab=>tab.dataset.sheetId===sheet.id);
    if(activeTab){const tabBox=activeTab.getBoundingClientRect(),strip=sheetTabs.getBoundingClientRect();if(tabBox.left<strip.left)sheetTabs.scrollLeft+=tabBox.left-strip.left;else if(tabBox.right>strip.right)sheetTabs.scrollLeft+=tabBox.right-strip.right;}
    const jump=state2.auditNavigate;if(jump?.sheetId===sheet.id){delete state2.auditNavigate;select(jump.row,jump.column,false);scroll.focus();}
    const find=state2.find;
    if(find?.navigate&&find.navigate.sheetId===sheet.id){const hit=find.navigate;delete find.navigate;select(hit.row,hit.column,false);}
    if(find?.open&&findDialog&&!findDialog.open)findDialog.showModal();
    if(state2.dataDialog&&dataDialog&&!dataDialog.open)dataDialog.showModal();
  });
  const findDialog=state2.find?.open?sheetsFindDialog({
    snapshot:host.snapshot,execute:host.execute,render:()=>{state2.calculatedRevision=undefined;host.render();},readOnly:host.readOnly,t,sheetId:sheet.id,excludedRows,
    navigate:hit=>{
      if(hit.sheetId===sheet.id){select(hit.row,hit.column,false);return;}
      state2.sheetId=hit.sheetId;state2.row=state2.anchorRow=hit.row;state2.column=state2.anchorColumn=hit.column;state2.scrollTop=state2.scrollLeft=0;
      state2.find!.navigate=hit;host.render();
    },close:()=>scroll.focus()
  },state2.find):undefined;
  if(findDialog)root2.append(findDialog);
  const data=state2.dataDialog?.sheetId===sheet.id?state2.dataDialog:undefined;
  const dataDialog=data?sheetsDataDialog({
    t,existing:effectiveFilters.get(sheet.id)??sheet.autoFilter,nativeFilter:nativeMode,
    sort:(keys,header,matchCase)=>{
      const current=host.snapshot();
      const command=sortDataRows(current,sheet.id,{range:data.range,keys,header,matchCase,locale:host.locale(),calculation:state2.calculatedRevision===current.revision?state2.calculation:undefined});
      const ok=executeCommand(command);if(ok)state2.calculatedRevision=undefined;return ok;
    },
    filter:criteria=>{
      const filter={range:data.range,criteria};
      if(nativeMode){
        const ok=executeCommand(setNativeAutoFilter(host.snapshot(),sheet.id,data.range,criteria));
        if(ok)state2.filters?.delete(sheet.id);
        return ok;
      }
      filterDataRows(host.snapshot(),sheet.id,filter);
      (state2.filters??=new Map()).set(sheet.id,filter);return true;
    },
    close:()=>{state2.dataDialog=undefined;host.render();queueMicrotask(()=>{if(host.isCurrent())document.querySelector<HTMLElement>('#sheets-scroll')?.focus();});}
  },data):undefined;
  if(dataDialog)root2.append(dataDialog);
  const pick=(...ids:string[])=>ribbonNodes(root2,...ids);
  installRibbon(root2,state2,t,[
    {id:'home',label:'ribbonHome',groups:[
      {label:'ribbonFont',rows:[pick('sheet-font','sheet-font-size'),pick('sheet-bold','sheet-italic','sheet-underline','sheet-text-color','sheet-fill-color','sheet-border','sheet-diagonal-open')]},
      {label:'ribbonAlignment',rows:[pick('sheet-align-start','sheet-align-center','sheet-align-end','sheet-wrap'),pick('sheet-merge','sheet-unmerge')]},
      {label:'ribbonNumbers',rows:[pick('sheet-number-format'),pick('sheet-custom-format')]},
      {label:'ribbonStyles',rows:[pick('sheet-named-style','sheet-conditional-open')]},
      {label:'sheetCharts',rows:[pick('sheet-chart-open')]},
      {label:'ribbonEditing',rows:[pick('sheet-find-open','sheet-clear'),pick('sheet-fill-down','sheet-fill-right','sheet-fill-series')]},{label:'sheetPasteSpecial',rows:[pick('sheet-paste-special')]},{label:'sheetAutoSum',rows:[pick('sheet-autosum')]}
    ]},
    {id:'cells',label:'ribbonCells',groups:[
      {label:'ribbonRows',rows:[pick('sheet-insert-rows','sheet-delete-rows'),pick('sheet-row-height'),pick('sheet-hide-rows','sheet-unhide-rows')]},
      {label:'ribbonColumns',rows:[pick('sheet-insert-columns','sheet-delete-columns'),pick('sheet-column-width'),pick('sheet-hide-columns','sheet-unhide-columns')]},
      {label:'ribbonWorksheets',rows:[pick('sheet-name','sheet-rename'),pick('sheet-delete','sheet-move-left','sheet-move-right','sheet-duplicate')]}
    ]},
    {id:'data',label:'ribbonData',groups:[
      {label:'ribbonData',rows:[pick('sheet-data-region','sheet-sort-open'),pick('sheet-filter-open','sheet-filter-clear','sheet-statistics-open'),pick('sheet-rtd-toggle')]},
      {label:'dataTableLabel',rows:[pick('sheet-table-create','sheet-table-convert')]},
      {label:'sheetValidation',rows:[pick('sheet-validation-open')]},
      {label:'sheetPivot',rows:[pick('sheet-pivot-open'),pick('sheet-pivot-refresh','sheet-pivot-remove')]},
      {label:'sheetAdvancedData',rows:[pick('sheet-advanced-split-open','sheet-advanced-duplicates-open'),pick('sheet-advanced-clean-open','sheet-advanced-flash-open'),pick('sheet-advanced-consolidate-open'),pick('sheet-advanced-goal-open','sheet-advanced-simulate-open')]}
    ]},
    {id:'formulas',label:'ribbonFormulas',groups:[
      {label:'ribbonCalculation',rows:[pick('sheet-formula-mode'),pick('sheet-recalculate','sheet-cancel-calculation')]},
      {label:'ribbonNumbers',rows:[pick('sheet-date-system')]},
      {label:'sheetNameManager',rows:[pick('sheet-name-manager')]},
      {label:'sheetAuditTitle',rows:[pick('sheet-audit-precedents','sheet-audit-dependents','sheet-audit-clear'),pick('sheet-audit-errors','sheet-audit-evaluate')]}
    ]},
    {id:'pageLayout',label:'sheetPrintLayout',groups:[{label:'sheetPrintSetup',rows:[pick('sheet-print-open')]}]},
    {id:'review',label:'sheetProtectionReview',groups:[{label:'sheetProtectionReview',rows:[pick('sheet-cell-protection'),pick('sheet-protect','sheet-workbook-protect')]}]},
    {id:'view',label:'ribbonView',groups:[
      {label:'ribbonWindow',rows:[pick('sheet-freeze','sheet-unfreeze'),pick('sheet-grid-lines','sheet-rtl')]}
    ]}
  ],()=>!host.composing()&&flush());
  // Sheet creation remains beside the real worksheet tabs.
  decorateOfficeButton(add,'add',true);
  for(const container of [toolbar,second,management])if(!container.childElementCount)container.remove();
  if(!management.isConnected&&controls2.childElementCount===1)controls2.remove();
  else if(!management.childElementCount)controls2.remove();
  return root2;
}
