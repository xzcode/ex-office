import {resolveDefinedName,definedNameKey,validateDefinedNameProfile,type DefinedName} from './defined-names.js';
/**
 * SHT-03 / SHT-04: reconstructed from the archived M3 recalculation worker.
 * Input must be an immutable workbook snapshot. All results are derived state,
 * never source cell values. No third-party spreadsheet engine or runtime eval.
 */
import { assert, assertCellAddress, OfficeError, type Cancellation } from '@office-ex/contracts';
import type { CellValue, DocumentSnapshot } from '@office-ex/core';
import { DATE_FUNCTIONS, evaluateDateFunction } from './date-functions.js';
import { M37_BY_NAME } from './m37-catalog.js';
import {resolveHyperlink,type HyperlinkTarget} from './hyperlink-target.js';
import {filterXml} from './m52-filter-xml.js';
import {LocalCubeContext,type CubeArgument,type CubeToken,type CubeRangeReader} from './m52-cube.js';
import {lookupLocalRtd} from './m52-rtd.js';
import {StableSum,StableMoments} from './numerical-stability.js';
const cubeFunctions:ReadonlySet<string>=new Set(['CUBEMEMBER','CUBEMEMBERPROPERTY','CUBESET','CUBESETCOUNT','CUBERANKEDMEMBER','CUBEVALUE','CUBEKPIMEMBER']);
import {getPivotData} from './m52-pivot-query.js';
import {convertWidth,bahtText} from './m52-width-baht.js';
import {bessel} from './m52-bessel.js';
import {M52_UTILITY_NAMES} from './m52-utility-catalog.js';
import {aggregateValues,lookupUtility,splitText,dollarText} from './m52-utility-evaluator.js';
import {sameVisibility,hiddenFormulaKeys,type CalculationVisibility} from './calculation-visibility.js';
import {matchesRowCriterion} from './row-filter.js';
import {M52_FINANCE_BY_NAME,type M52FinanceFunction} from './m52-finance-catalog.js';
import {evaluateM52Finance} from './m52-finance-evaluator.js';
import {M52_ARRAY_BY_NAME} from './m52-array-catalog.js';
import {evaluateM52Array} from './m52-array-evaluator.js';
import {M52_BY_NAME,type M52Function} from './m52-catalog.js';
import {evaluateM52Range,m52Collection,m52Dense} from './m52-evaluator.js';
import {M50_BY_NAME,type M50Function} from './m50-catalog.js';
import {evaluateM50Scalar} from './m50-evaluator.js';
import {M48_BY_NAME,type M48Function} from './m48-catalog.js';
import {evaluateM48Scalar,evaluateM48Range,m48Collection,m48Dense} from './m48-evaluator.js';
import {M47_BY_NAME,type M47Function} from './m47-catalog.js';
import {evaluateM47Scalar,evaluateM47Range,m47Collection,m47Dense,type M47Input} from './m47-evaluator.js';
import { evaluateM37Scalar,evaluateM37Range,m37Collection,m37IsPaired,type M37Input,type M37Result } from './m37-evaluator.js';
const dateFunctions:ReadonlySet<string> = new Set(DATE_FUNCTIONS);
const volatileFunctions:ReadonlySet<string>=new Set(['NOW','TODAY','RAND','RANDBETWEEN','RANDARRAY']);
import { parseFormula, serializeFormula, walkFormula, isSupportedFunction, canonicalFunctionName, formulaLocalName, isFormulaLocalName, formulaMayReturnArray, formulaExplicitArrayResult, ARRAY_FUNCTIONS, ARRAY_SHAPE_FUNCTIONS, HIGHER_ORDER_FUNCTIONS, type FormulaNode, type FormulaReference, type FormulaRange, type FormulaError } from './formula.js';
import { ARRAY_CELL_LIMIT, checkArraySize, createArray, arrayAt, asArrayValue, freezeArray, type CalculationArray, type ArrayValue } from './array-values.js';
import { sequenceArray, transposeArray, filterArray, sortArray, sortByArray, uniqueArray } from './array-functions.js';
import {sliceArray,stackArrays,selectArray,expandArray,flattenArray,wrapArray} from './array-shapes.js';
import { lookupMatch, type LookupVector } from './lookup-functions.js';
export type {CalculationArray} from './array-values.js';

export type WorkbookSnapshot = Extract<DocumentSnapshot['document'], {kind:'sheets'}>;
/** Only scalar cells and workbook/sheet identity participate in calculation.
 * Formatting, rich-text runs, charts, row geometry and resources do not
 * need to cross the worker boundary. Full model snapshots remain accepted. */
export interface CalculationWorkbook {
  readonly definedNames?:readonly DefinedName[];
 readonly kind:'sheets';
 readonly documentId:string;
 readonly dateSystem?:'1900'|'1904';
 readonly sheets:readonly (CalculationVisibility&{readonly id:string;readonly name:string;readonly cells:Readonly<Record<string,{readonly value:CellValue}>>;
   readonly merges?:readonly CalculationRegion[];
   readonly tables?:readonly {readonly range:CalculationRegion}[];
 })[];
}
export interface CalculationRegion {readonly row:number;readonly column:number;readonly rowCount:number;readonly columnCount:number}
type SheetSnapshot = CalculationWorkbook['sheets'][number];
export type CalculatedValue = Exclude<CellValue, {kind:'formula'}>;
type ErrorValue = Extract<CalculatedValue, {kind:'error'}>;
type BooleanValue = Extract<CalculatedValue, {kind:'boolean'}>;
type NumberValue = Extract<CalculatedValue, {kind:'number'}>;
export type CalculationState = 'valid' | 'error' | 'unsupported' | 'stale';
export type CalculationReason = 'dependency' | 'unsupported-syntax' | 'unknown-function' | 'cycle';
export interface CalculationSpill {
  readonly anchor:{readonly sheetId:string;readonly row:number;readonly column:number};
  readonly rowOffset:number;readonly columnOffset:number;
  readonly rows:number;readonly columns:number;
}
export interface CalculationCell {
  readonly state: CalculationState;
  readonly value?: CalculatedValue;
  readonly reason?: CalculationReason;
  readonly array?:CalculationArray;
  readonly spill?:CalculationSpill;
  readonly dynamicArray?:true;
  readonly hyperlink?:HyperlinkTarget;
  /** Derived OLAP member/set identity, never inferred from its display caption. */
  readonly cube?:CubeToken;
}
type MutableResult = { -readonly [K in keyof CalculationCell]: CalculationCell[K] };
/** Post-order events from actual evaluated nodes, not simulated substitutions.
 * Ranges and closures are described without evaluating additional cells. */
export interface CalculationTraceStep {
 readonly source:string;
 readonly depth:number;
 readonly kind:'scalar'|'range'|'array'|'lambda'|'unsupported'|'stale';
 readonly value?:CalculatedValue;
 readonly rows?:number;
 readonly columns?:number;
}
export interface CalculationTrace {readonly steps:readonly CalculationTraceStep[];readonly truncated:boolean}
export interface CalculationOptions {
  traceCell?:{readonly sheetId:string;readonly row:number;readonly column:number};
  maxSteps?: number;
  maxDepth?: number;
  maxArrayCells?:number;
  maxRows?:number;
  maxColumns?:number;
  cancellation?: Cancellation;
  /** Supply a monotonic clock together with the deadline. */
  now?: () => number;
  deadline?: number;
  /** Wall-clock epoch milliseconds, interpreted in the host's local timezone. Independent of the monotonic deadline clock. */
  wallClock?:()=>number;
  /** Injectable uniform entropy in [0,1); ordinary evaluation uses Math.random. */
  random?:()=>number;
  cachedValues?: ReadonlyMap<string, CalculatedValue>;
  cachedSources?: ReadonlyMap<string, string>;
}
export interface CalculationResult {
  readonly trace?:CalculationTrace;
  readonly cells: ReadonlyMap<string, CalculationCell>;
  readonly computedCells: number;
  readonly steps: number;
  readonly spills:ReadonlyMap<string,CalculationArray>;
  get(sheetId: string, row: number, column: number): CalculationCell;
  /** Pure expression preview over this completed calculation. It does not
   * allocate spill cells, mutate source, or change the returned result map. */
  evaluate(sheetId:string,source:string,position?:{readonly row:number;readonly column:number}):CalculationCell;
}
interface IndexedCell { key: string; row: number; column: number }
interface Rectangle { sheetId: string; row1: number; row2: number; column1: number; column2: number; owner: string }
interface RangeTree { center: number; crossing: Rectangle[]; left?: RangeTree; right?: RangeTree }
interface PendingValue { kind: 'pending'; reason: CalculationReason; state: 'stale' | 'unsupported' }
interface LambdaValue {sheetId:string;kind:'lambda-value';parameters:readonly string[];body:FormulaNode;environment:Environment}
interface Binding {value?:EvaluationValue;read?:()=>EvaluationValue;reading?:boolean;omitted?:true}
type Environment=ReadonlyMap<string,Binding>;
type EvaluationValue = CalculatedValue | PendingValue | {kind:'range-value'; range:Rectangle; dynamicReference?:true} | ArrayValue | LambdaValue;
interface ParsedCell { source: string; ast?: FormulaNode; unsupported?: boolean; dynamicReference?:boolean; volatile?:boolean }
interface FormulaEntry { sheetId: string; row: number; column: number; parsed: ParsedCell }
interface SheetIndexState { keys: string[]; formulaKeys: string[]; all: SparseSheetIndex; formulas: SparseSheetIndex }
type Dependencies = Map<string, Set<string>>;

export function calculationKey(sheetId: string, row: number, column: number): string {
  return `${sheetId}!${row}:${column}`;
}
class SparseSheetIndex {
  readonly rows: number[];
  #byRow = new Map<number, IndexedCell[]>();
  #byColumn = new Map<number, IndexedCell[]>();
  constructor(sheet: SheetSnapshot, tick: () => void = () => {}) {
    for (const key of Object.keys(sheet.cells)) {
      tick();
      const [row, column] = key.split(":").map(Number);
      const entries = this.#byRow.get(row) ?? [];
      const cell={key,row,column};entries.push(cell);
      this.#byRow.set(row, entries);
      const columnEntries=this.#byColumn.get(column)??[];columnEntries.push(cell);this.#byColumn.set(column,columnEntries);
    }
    this.rows = [...this.#byRow.keys()].sort((a, b) => a - b);
    for (const entries of this.#byRow.values()) entries.sort((a, b) => a.column - b.column);
    for (const entries of this.#byColumn.values()) entries.sort((a,b)=>a.row-b.row);
  }
  *range(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number,tick?:()=>void): IterableIterator<IndexedCell> {
    // The common whole-column and vertical lookup case must never walk
    // every populated row in unrelated columns. Single-column traversal
    // is still in native row-major order.
    if(firstColumn===lastColumn){
      const entries=this.#byColumn.get(firstColumn);if(!entries)return;
      let lo=0,hi=entries.length;
      while(lo<hi){const mid=lo+hi>>>1;if(entries[mid]!.row<firstRow)lo=mid+1;else hi=mid;}
      for(let i=lo;i<entries.length&&entries[i]!.row<=lastRow;i++)yield entries[i]!;
      return;
    }
    const first=lowerBound(this.rows,firstRow),last=lowerBound(this.rows,lastRow+1);
    if(lastColumn-firstColumn<8&&last-first>64){
      const cursors:{entries:IndexedCell[];at:number;end:number}[]=[];
      let cardinality=0;
      for(let c=firstColumn;c<=lastColumn;c++){
        tick?.();const entries=this.#byColumn.get(c);if(!entries)continue;
        const seek=(target:number)=>{let lo=0,hi=entries.length;while(lo<hi){const mid=lo+hi>>>1;if(entries[mid]!.row<target)lo=mid+1;else hi=mid;}return lo;};
        const at=seek(firstRow),end=seek(lastRow+1);
        if(at<end){cursors.push({entries,at,end});cardinality+=end-at;}
      }
      // Merge only when the index is genuinely selective. Dense regions
      // retain the existing row-major path, avoiding additional allocations.
      if(cardinality*Math.max(1,cursors.length)<last-first){
        while(cursors.length){
          let best=0;
          for(let i=1;i<cursors.length;i++){
            tick?.();const a=cursors[i]!.entries[cursors[i]!.at]!,b=cursors[best]!.entries[cursors[best]!.at]!;
            if(a.row<b.row||a.row===b.row&&a.column<b.column)best=i;
          }
          const cursor=cursors[best]!;yield cursor.entries[cursor.at++]!;
          if(cursor.at===cursor.end)cursors.splice(best,1);
        }
        return;
      }
    }
    for (let r = first; r < this.rows.length && this.rows[r] <= lastRow; r++) {
      tick?.();const entries = this.#byRow.get(this.rows[r])!;
      let lo = 0, hi = entries.length;
      while (lo < hi) {
        const mid = lo + hi >>> 1;
        if (entries[mid].column < firstColumn) lo = mid + 1;
        else hi = mid;
      }
      for (let c = lo; c < entries.length && entries[c].column <= lastColumn; c++) yield entries[c];
    }
  }
}
function lowerBound(values: readonly number[], target: number): number {
  let lo = 0, hi = values.length;
  while (lo < hi) {
    const mid = lo + hi >>> 1;
    if (values[mid] < target) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}
class RangeDependencyIndex {
  #sheets = new Map<string, RangeTree | undefined>();
  constructor(ranges: readonly Rectangle[], tick: () => void = () => {}) {
    const groups = new Map<string, Rectangle[]>();
    for (const range of ranges) {
      tick();
      const group = groups.get(range.sheetId) ?? [];
      group.push(range);
      groups.set(range.sheetId, group);
    }
    const build = (items: Rectangle[]): RangeTree | undefined => {
      if (!items.length) return void 0;
      const ends = items.flatMap((i) => [i.row1, i.row2]).sort((a, b) => a - b), center = ends[Math.floor(ends.length / 2)];
      const left: Rectangle[] = [], right: Rectangle[] = [], crossing: Rectangle[] = [];
      for (const item of items) {
        tick();
        if (item.row2 < center) left.push(item);
        else if (item.row1 > center) right.push(item);
        else crossing.push(item);
      }
      return { center, crossing, ...left.length ? { left: build(left) } : {}, ...right.length ? { right: build(right) } : {} };
    };
    for (const [id, ranges2] of groups) this.#sheets.set(id, build(ranges2));
  }
  query(sheetId: string, row: number, column: number, tick?: () => void): string[] {
    let node = this.#sheets.get(sheetId);
    const owners: string[] = [];
    while (node) {
      for (const range of node.crossing) {
        tick?.();
        if (row >= range.row1 && row <= range.row2 && column >= range.column1 && column <= range.column2) owners.push(range.owner);
      }
      node = row < node.center ? node.left : row > node.center ? node.right : void 0;
    }
    return owners;
  }
}
const blank: CalculatedValue = Object.freeze({ kind: "blank" });
const num = (value: number): NumberValue | ErrorValue => Number.isFinite(value) ? { kind: "number", value: Object.is(value, -0) ? 0 : value } : error("#NUM!");
const error = (value: FormulaError): ErrorValue => ({ kind: "error", value });
const bool = (value: boolean): BooleanValue => ({ kind: "boolean", value });
const pending = (reason: CalculationReason = "dependency", state: PendingValue["state"] = "stale"): PendingValue => ({ kind: "pending", reason, state });
function baseScalar(value: EvaluationValue): CalculatedValue | PendingValue {
  if(value.kind==='array-value')return value.array.values.length===1?value.array.values[0]!:pending('unsupported-syntax','unsupported');
  if(value.kind==='lambda-value')return error('#CALC!');
  return value.kind === "range-value" ? pending("unsupported-syntax", "unsupported") : value;
}
function numeric(value: CalculatedValue): number | ErrorValue {
  if (value.kind === "number") return value.value;
  if (value.kind === "blank") return 0;
  if (value.kind === "boolean") return Number(value.value);
  if (value.kind === "error") return value;
  const text = value.value.trim();
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) return error("#VALUE!");
  const number = Number(text);
  return Number.isFinite(number) ? number : error("#NUM!");
}
function logical(value: CalculatedValue): boolean | ErrorValue {
  if (value.kind === "boolean") return value.value;
  if (value.kind === "blank") return false;
  if (value.kind === "number") return value.value !== 0;
  if (value.kind === "error") return value;
  if (value.value.toUpperCase() === "TRUE") return true;
  if (value.value.toUpperCase() === "FALSE") return false;
  return error("#VALUE!");
}
function textValue(value: CalculatedValue): string {
  return value.kind === "blank" ? "" : value.kind === "boolean" ? value.value ? "TRUE" : "FALSE" : String(value.value);
}
function comparison(a: CalculatedValue, b: CalculatedValue): number {
  if (a.kind === "blank") a = b.kind === "string" ? { kind: "string", value: "" } : b.kind === "boolean" ? bool(false) : num(0);
  if (b.kind === "blank") b = a.kind === "string" ? { kind: "string", value: "" } : a.kind === "boolean" ? bool(false) : num(0);
  const rank = (v: CalculatedValue) => v.kind === "number" ? 0 : v.kind === "string" ? 1 : 2;
  if (a.kind !== b.kind) return rank(a) - rank(b);
  const av = a.kind === "string" ? a.value.toUpperCase() : "value" in a ? a.value : 0;
  const bv = b.kind === "string" ? b.value.toUpperCase() : "value" in b ? b.value : 0;
  return av === bv ? 0 : av < bv ? -1 : 1;
}
/** Spreadsheet wildcards, with tilde escaping. Never compile user text to
 * executable regular expressions. Every backtrack is charged to the same
 * calculation budget as a cell lookup. */
type WildToken={kind:'literal';value:string}|{kind:'star'|'any'};
function wildcardMatcher(pattern:string,tick:()=>void,prefix=false):(text:string)=>boolean{
  const raw=Array.from(pattern.toUpperCase()),tokens:WildToken[]=[];
  for(let i=0;i<raw.length;i++){
    tick();const c=raw[i]!;
    if(c==='~'&&i+1<raw.length&&['~','*','?'].includes(raw[i+1]!))tokens.push({kind:'literal',value:raw[++i]!});
    else if(c==='*'){if(tokens.at(-1)?.kind!=='star')tokens.push({kind:'star'});}
    else if(c==='?')tokens.push({kind:'any'});
    else tokens.push({kind:'literal',value:c});
  }
  if(prefix&&tokens.at(-1)?.kind!=='star')tokens.push({kind:'star'});
  return text=>{
    const chars=Array.from(text.toUpperCase());let i=0,j=0,star=-1,resume=0;
    while(i<chars.length){
      tick();const token=tokens[j];
      if(token?.kind==='any'||token?.kind==='literal'&&token.value===chars[i]){i++;j++;continue;}
      if(token?.kind==='star'){star=j++;resume=i;continue;}
      if(star>=0){j=star+1;i=++resume;continue;}
      return false;
    }
    while(tokens[j]?.kind==='star'){tick();j++;}
    return j===tokens.length;
  };
}
type Criterion=(value:CalculatedValue)=>boolean;
const errorNames=new Set(['#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A']);
function compileCriterion(value:CalculatedValue,tick:()=>void,zeroBlank=false):Criterion|PendingValue{
  let op='=',operand:CalculatedValue=value;
  if(value.kind==='blank')operand=num(0);
  if(value.kind==='string'){
    if(value.value.length>255)return pending('unsupported-syntax','unsupported');
    const match=/^(<=|>=|<>|=|<|>)([\s\S]*)$/.exec(value.value);
    const body=match?match[2]!:value.value;
    if(match)op=match[1]!;
    if(/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(body.trim())&&Number.isFinite(Number(body)))operand=num(Number(body));
    else if(/^(TRUE|FALSE)$/i.test(body))operand=bool(body.toUpperCase()==='TRUE');
    else if(errorNames.has(body.toUpperCase()))operand=error(body.toUpperCase() as FormulaError);
    else operand={kind:'string',value:body};
  }
  const compare=(c:number)=>op==='='?c===0:op==='<>'?c!==0:op==='<'?c<0:op==='>'?c>0:op==='<='?c<=0:c>=0;
  if(operand.kind==='string'){
    const text=operand.value;
    if(text==='')return v=>op==='='?(v.kind==='blank'||v.kind==='string'&&v.value===''):op==='<>'?!(v.kind==='blank'||v.kind==='string'&&v.value===''):v.kind==='string'&&compare(comparison(v,operand));
    if((op==='='||op==='<>')&&/[*?~]/.test(text)){
      const matches=wildcardMatcher(text,tick);
      return v=>{const equal=v.kind==='string'&&matches(v.value);return op==='='?equal:!equal;};
    }
    return v=>v.kind==='string'?compare(comparison(v,operand)):op==='<>';
  }
  if(operand.kind==='number')return v=>{
    if(v.kind==='blank')return zeroBlank?compare(-Math.sign(operand.value)):op==='<>'
    // Equality criteria also admit a numeric string. Ordered comparisons
    // are restricted to actual numeric cells, as with ordinary reports.
    if(v.kind==='string'&&(op==='='||op==='<>')){const n=numeric(v);return typeof n==='number'?compare(n===operand.value?0:n<operand.value?-1:1):op==='<>';}
    return v.kind==='number'?compare(v.value===operand.value?0:v.value<operand.value?-1:1):op==='<>'
  };
  if(operand.kind==='boolean'||operand.kind==='error')return v=>op==='='?v.kind===operand.kind&&v.value===operand.value:op==='<>'?!(v.kind===operand.kind&&v.value===operand.value):false;
  return pending('unsupported-syntax','unsupported');
}
const rowCount=(r:Rectangle)=>r.row2-r.row1+1;
const columnCount=(r:Rectangle)=>r.column2-r.column1+1;
const sameShape=(a:Rectangle,b:Rectangle)=>rowCount(a)===rowCount(b)&&columnCount(a)===columnCount(b);
const statisticAliases:Readonly<Record<string,string>>={
  'STDEV.S':'STDEV','STDEV.P':'STDEVP','VAR.S':'VAR','VAR.P':'VARP'
};
function decimalRound(value: number, digits: number, mode:'nearest'|'up'|'down'='nearest'): NumberValue | ErrorValue {
  const precision = Math.trunc(digits);
  if (precision > 308) return num(value);
  if (precision < -308) return mode==='up'&&value!==0?error('#NUM!'):num(0);
  const shift = (n: number, exponent: number): number => {
    const [base, exp = "0"] = String(n).split("e");
    return Number(`${base}e${Number(exp) + exponent}`);
  };
  const shifted = shift(Math.abs(value), precision);
  if (!Number.isFinite(shifted)) return num(value);
  const rounded=mode==='up'?Math.ceil(shifted)||Number(value!==0):mode==='down'?Math.floor(shifted):Math.floor(shifted+0.5);
  return num(Math.sign(value) * shift(rounded, -precision));
}
function sameValue(a: CellValue | undefined, b: CellValue | undefined): boolean {
  if (a === b) return true;
  if (!a || !b || a.kind !== b.kind) return false;
  if(a.kind==='string'&&b.kind==='string')return a.value===b.value&&JSON.stringify(a.phonetic??null)===JSON.stringify(b.phonetic??null);
  return a.kind === "blank" || (a.kind === "formula" && b.kind === "formula" ? a.source === b.source : "value" in a && "value" in b && a.value === b.value);
}
function sameRegions(a:readonly CalculationRegion[]|undefined,b:readonly CalculationRegion[]|undefined):boolean {
  return a===b||(!a?.length&&!b?.length)||!!a&&!!b&&a.length===b.length&&a.every((r,i)=>{const next=b[i]!;return r.row===next.row&&r.column===next.column&&r.rowCount===next.rowCount&&r.columnCount===next.columnCount;});
}
export class WorkbookCalculator {
  #previous: CalculationWorkbook | undefined;
  #results = new Map<string, CalculationCell>();
  #parsed = new Map<string, ParsedCell>();
  #index = new RangeDependencyIndex([]);
  #sheetIndexes = new Map<string, SheetIndexState>();
  #dependencies: Dependencies = new Map();
  #reverse: Dependencies = new Map();
  #limits='';
  calculate(document: CalculationWorkbook, options: CalculationOptions = {}): CalculationResult {
    assert(document.kind === "sheets", "invalid", "Expected workbook");
    let steps = 0, computedCells = 0;
    const computedKeys=new Set<string>();
    const maximum = options.maxSteps ?? 1e6, maxDepth = options.maxDepth ?? 256;
    const maxArrayCells=options.maxArrayCells??ARRAY_CELL_LIMIT,maxRows=options.maxRows??1048576,maxColumns=options.maxColumns??16384;
    assert(Number.isSafeInteger(maxArrayCells)&&maxArrayCells>0&&maxArrayCells<=ARRAY_CELL_LIMIT,'invalid','Invalid array cell budget');
    assert(Number.isInteger(maxRows)&&maxRows>0&&maxRows<=1048576&&Number.isInteger(maxColumns)&&maxColumns>0&&maxColumns<=16384,'invalid','Invalid calculation grid limits');
    const limits=`${maxArrayCells}:${maxRows}:${maxColumns}`;
    assert(Number.isSafeInteger(maximum) && maximum > 0 && maximum <= 1e8, "invalid", "Invalid calculation budget");
    assert(Number.isInteger(maxDepth) && maxDepth >= 1 && maxDepth <= 512, "invalid", "Invalid calculation depth budget");
    assert(options.deadline === undefined || (Number.isFinite(options.deadline) && typeof options.now === "function"), "invalid", "A finite deadline requires a monotonic clock");
    let deadline=options.deadline;
    const previewTimeBudget=deadline===undefined?undefined:Math.max(1,deadline-options.now!());
    const tick = () => {
      assert(++steps <= maximum, "limit", "Formula calculation step budget exceeded");
      if ((steps & 127) === 1) {
        options.cancellation?.throwIfCancelled();
        if (deadline !== void 0 && options.now) assert(options.now() <= deadline, "limit", "Calculation deadline exceeded");
      }
    };
    tick();
    const sheets = new Map(document.sheets.map((sheet) => [sheet.id, sheet]));
    const names = new Map(document.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet.id]));
    const hiddenFormulaSets=new Map(document.sheets.map(sheet=>[sheet.id,new Set(hiddenFormulaKeys(sheet))]));
    const hyperlinkTargets=new Map<string,HyperlinkTarget>();
    const cubeTargets=new Map<string,CubeToken>(),previewCubeTargets=new Map<string,CubeToken>();
    validateDefinedNameProfile(document);
    const namedWorkbook=!!document.definedNames?.length;
    const structureChanged = !this.#previous || JSON.stringify(this.#previous.definedNames??[])!==JSON.stringify(document.definedNames??[]) || this.#limits!==limits || this.#previous.documentId !== document.documentId || (this.#previous.dateSystem??'1900')!==(document.dateSystem??'1900') || this.#previous.sheets.length !== document.sheets.length || this.#previous.sheets.some((s, i) => {const next=document.sheets[i];return s.id!==next?.id||s.name!==next?.name||!sameVisibility(s,next)||!sameRegions(s.merges,next?.merges)||!sameRegions(s.tables?.map(t=>t.range),next?.tables?.map(t=>t.range));});
    const changed = new Set<string>();
    const formulaEntries = new Map<string, FormulaEntry>();
    const parsed = new Map<string, ParsedCell>(), sheetIndexes = new Map<string, SheetIndexState>();
    const indexes = new Map<string, SparseSheetIndex>(), formulaIndexes = new Map<string, SparseSheetIndex>();
    let formulasChanged = structureChanged;
    const previousSheets=new Map(this.#previous?.sheets.map(s=>[s.id,s])??[]);
    for (const sheet of document.sheets) {
      const before = previousSheets.get(sheet.id), prior = this.#sheetIndexes.get(sheet.id);
      let state: SheetIndexState;
      if (prior && before?.cells === sheet.cells) state = prior;
      else {
        const keys = Object.keys(sheet.cells), formulaKeys: string[] = [];
        let coordinatesChanged = !prior || keys.length !== prior.keys.length, formulaCoordinatesChanged = !prior;
        for (let index = 0; index < keys.length; index++) {
          if ((index & 1023) === 0) tick();
          const key = keys[index], cell = sheet.cells[key], old = before?.cells[key];
          if (!old) coordinatesChanged = true;
          if (!sameValue(old?.value, cell.value)) changed.add(`${sheet.id}!${key}`);
          if (cell.value.kind === "formula") formulaKeys.push(key);
          if (cell.value.kind === "formula" !== (old?.value.kind === "formula")) formulaCoordinatesChanged = true;
        }
        if (before && coordinatesChanged) for (const key of prior?.keys ?? Object.keys(before.cells)) {
          tick();
          if (Object.hasOwn(sheet.cells, key)) continue;
          changed.add(`${sheet.id}!${key}`);
          if (before.cells[key].value.kind === "formula") formulaCoordinatesChanged = true;
        }
        const all = !coordinatesChanged && prior ? prior.all : new SparseSheetIndex(sheet, tick);
        const formulaCells: Record<string, SheetSnapshot["cells"][string]> = {};
        if (formulaCoordinatesChanged) for (const key of formulaKeys) formulaCells[key] = sheet.cells[key];
        const formulas = !formulaCoordinatesChanged && prior ? prior.formulas : new SparseSheetIndex({ ...sheet, cells: formulaCells }, tick);
        state = { keys, formulaKeys, all, formulas };
      }
      sheetIndexes.set(sheet.id, state);
      indexes.set(sheet.id, state.all);
      formulaIndexes.set(sheet.id, state.formulas);
      for (const cellKey of state.formulaKeys) {
        const value = sheet.cells[cellKey].value;
        assert(value.kind === "formula", "invalid", "Stale formula index");
        tick();
        const key = `${sheet.id}!${cellKey}`;
        let item = this.#parsed.get(key);
        if (!item || item.source !== value.source) {
          formulasChanged = true;
          item = { source: value.source };
          try {
            item.ast = parseFormula(value.source, { cancellation: options.cancellation });
            walkFormula(item.ast,node=>{tick();if(node.kind==='call'){const name=canonicalFunctionName(node.name);if(['INDIRECT','OFFSET'].includes(name))item!.dynamicReference=true;if(volatileFunctions.has(name)||cubeFunctions.has(name)||name==='RTD')item!.volatile=true;}});
          } catch (failure) {
            if (!(failure instanceof OfficeError) || !["unsupported", "invalid"].includes(failure.code)) throw failure;
            item.unsupported = true;
          }
        }
        parsed.set(key, item);
        const [row, column] = cellKey.split(":").map(Number);
        formulaEntries.set(key, { sheetId: sheet.id, row, column, parsed: item });
      }
    }
    if (parsed.size !== this.#parsed.size) formulasChanged = true;
    const resolve = (reference: FormulaReference, current: string): string | undefined => reference.sheet === void 0 ? current : names.get(reference.sheet.toLowerCase());
    const rectangle = (node: FormulaReference | FormulaRange, current: string, owner: string): Rectangle | undefined => {
      const a = node.kind === "range" ? node.start : node, b = node.kind === "range" ? node.end : node;
      const sheetId = resolve(a, current), endId = resolve(b, sheetId ?? current);
      if (!sheetId || endId !== sheetId) return void 0;
      return { sheetId, row1: Math.min(a.row, b.row), column1: Math.min(a.column, b.column), row2: Math.max(a.row, b.row), column2: Math.max(a.column, b.column), owner };
    };
    const readLocalRange:CubeRangeReader=name=>{
      const d=resolveDefinedName(document,name);if(!d)return undefined;
      const ast=parseFormula(d.source);if(ast.kind!=='range'&&ast.kind!=='reference')return 'unsupported';
      const r=rectangle(ast,d.sheetId??'','@cube');if(!r)return 'unsupported';
      const nr=r.row2-r.row1+1,nc=r.column2-r.column1+1;
      if(nr>10001||nc>32||nr*nc>100000)return 'unsupported';
      const sheet=sheets.get(r.sheetId);if(!sheet)return 'unsupported';
      const rows:CalculatedValue[][]=[];
      for(let row=r.row1;row<=r.row2;row++){
        const cells:CalculatedValue[]=[];
        for(let col=r.column1;col<=r.column2;col++){
          tick();const v=sheet.cells[row+':'+col]?.value??blank;
          if(v.kind==='formula')return 'unsupported';
          cells.push(v.kind==='string'?{kind:'string',value:v.value}:v);
        }
        rows.push(cells);
      }
      return rows;
    };
    const cubeContext=new LocalCubeContext(readLocalRange,tick);
    const ranges: Rectangle[] = [];
    const deps: Dependencies = formulasChanged ? new Map() : this.#dependencies;
    const reverse: Dependencies = formulasChanged ? new Map() : this.#reverse;
    if (formulasChanged) for (const [key, entry] of formulaEntries) {
      const dependencies = new Set<string>();
      deps.set(key, dependencies);
      if (entry.parsed.ast) walkFormula(entry.parsed.ast, (node) => {
        if (node.kind !== "reference" && node.kind !== "range") return;
        tick();
        const range = rectangle(node, entry.sheetId, key);
        if (!range) return;
        ranges.push(range);
        for (const item of formulaIndexes.get(range.sheetId)!.range(range.row1,range.column1,range.row2,range.column2,tick)) {
          tick();
          const dependency = `${range.sheetId}!${item.key}`;
          dependencies.add(dependency);
          const dependents = reverse.get(dependency) ?? new Set<string>();
          dependents.add(key);
          reverse.set(dependency, dependents);
        }
      });
    }
    const rangeIndex = formulasChanged ? new RangeDependencyIndex(ranges, tick) : this.#index, dirty = new Set<string>();
    if (structureChanged||options.traceCell) for (const key of formulaEntries.keys()) dirty.add(key);
    else {
      for (const key of changed) {
        if (formulaEntries.has(key)) dirty.add(key);
        const [sheetId, coordinate] = key.split("!"), [row, col] = coordinate.split(":").map(Number);
        for (const owner of this.#index === rangeIndex ? rangeIndex.query(sheetId, row, col, tick) : [...this.#index.query(sheetId, row, col, tick), ...rangeIndex.query(sheetId, row, col, tick)]) if (formulaEntries.has(owner)) dirty.add(owner);
      }
      for (const [key, entry] of formulaEntries) {
        const prior = this.#results.get(key);
        if (!prior) dirty.add(key);
        else if (prior.state === "unsupported" || prior.state === "stale") {
          const supplied = options.cachedSources?.get(key) === entry.parsed.source || !options.cachedSources ? options.cachedValues?.get(key) : undefined;
          if (supplied !== undefined && !sameValue(supplied, prior.value)) dirty.add(key);
        }
      }
    }
    // Volatile scalar cells participate in the ordinary reverse dependency
    // graph; other scalar cells need not be recalculated on an unchanged input.
    for(const [key,item] of parsed)if(item.volatile)dirty.add(key);
    if((document.definedNames??[]).some(d=>{
      let found=false;
      walkFormula(parseFormula(d.source,{cancellation:options.cancellation}),node=>{tick();if(node.kind==='call'&&(volatileFunctions.has(canonicalFunctionName(node.name))||cubeFunctions.has(canonicalFunctionName(node.name))||canonicalFunctionName(node.name)==='RTD'))found=true;});
      return found;
    }))for(const key of formulaEntries.keys())dirty.add(key);
    const filters=document.sheets.some(s=>!!s.autoFilter?.criteria.length),pivots=document.sheets.some(s=>!!s.pivot);
    if(changed.size&&(filters||pivots)){
      for(const [key,item]of parsed){
        let contextual=false;if(item.ast)walkFormula(item.ast,n=>{tick();if(n.kind==='call'&&(filters&&['SUBTOTAL','AGGREGATE'].includes(canonicalFunctionName(n.name))||pivots&&canonicalFunctionName(n.name)==='GETPIVOTDATA'))contextual=true;});
        if(contextual)dirty.add(key);
      }
    }
    const queue = [...dirty];
    for (let head = 0; head < queue.length; head++) for (const owner of reverse.get(queue[head]) ?? []) {
      tick();
      if (!dirty.has(owner)) { dirty.add(owner); queue.push(owner); }
    }
    const dynamicReferenceWorkbook=[...parsed.values()].some(item=>item.dynamicReference)||(document.definedNames??[]).some(d=>{
      let found=false;
      walkFormula(parseFormula(d.source,{cancellation:options.cancellation}),node=>{tick();if(node.kind==='call'&&['INDIRECT','OFFSET'].includes(canonicalFunctionName(node.name)))found=true;});
      return found;
    });
    if(dynamicReferenceWorkbook)for(const key of formulaEntries.keys())dirty.add(key);
    const dynamicWorkbook=dynamicReferenceWorkbook||namedWorkbook||[...parsed.values()].some(item=>!!item.ast&&formulaMayReturnArray(item.ast))||[...this.#results.values()].some(cell=>!!cell.spill);
    // Spill extents are data-dependent. Until all participating dependencies
    // have a stable derived coordinate index, recalculate this profile as a
    // unit. Scalar-only workbooks retain the existing sparse dirty graph.
    if(dynamicWorkbook&&(dirty.size||changed.size||formulasChanged||structureChanged))for(const key of formulaEntries.keys())dirty.add(key);
    let results = new Map<string, CalculationCell>();
    for (const key of formulaEntries.keys()) if (!dirty.has(key) && this.#results.has(key)) results.set(key, this.#results.get(key)!);
    let spillView=new Map<string,CalculationCell>();
    if(!dirty.size)for(const [key,value] of this.#results)if(value.spill){spillView.set(key,value);results.set(key,value);}
    const dynamicReads=new Map<string,Set<string>>();
    const derivedReverse:Dependencies=new Map();
    const forcedCycles=new Set<string>();
    let previewKey:string|undefined,previewCycle=false,inPreview=false;
    // Snapshot time once per calculate() call. Repeated spill stabilization
    // passes must not advance time or redraw an already evaluated random site.
    let wallTime:Date|undefined;
    type Samples=Map<string,WeakMap<FormulaNode,number[]>>;
    type Ordinals=Map<string,WeakMap<FormulaNode,number>>;
    const samples:Samples=new Map(),previewSamples:Samples=new Map();
    const ordinals:Ordinals=new Map(),previewOrdinals:Ordinals=new Map();
    const draw=(owner:string,node:FormulaNode):number=>{
      const sampleMap=inPreview?previewSamples:samples,ordinalMap=inPreview?previewOrdinals:ordinals;
      let bySite=sampleMap.get(owner);if(!bySite){bySite=new WeakMap();sampleMap.set(owner,bySite);}
      let counters=ordinalMap.get(owner);if(!counters){counters=new WeakMap();ordinalMap.set(owner,counters);}
      const i=counters.get(node)??0;counters.set(node,i+1);
      let values=bySite.get(node);if(!values){values=[];bySite.set(node,values);}
      if(values[i]===undefined){
        const n=(options.random??Math.random)();
        assert(Number.isFinite(n)&&n>=0&&n<1,'invalid','Invalid calculation entropy');
        values[i]=n;
      }
      return values[i]!;
    };
    const previewAffected=new Set<string>(),previewCache=new Map<string,CalculationCell>(),previewActive=new Set<string>();
    function* rangeEntries(r:Rectangle):IterableIterator<IndexedCell>{
      if(!spillView.size){yield* indexes.get(r.sheetId)!.range(r.row1,r.column1,r.row2,r.column2,tick);return;}
      const entries=new Map<string,IndexedCell>();
      for(const entry of indexes.get(r.sheetId)!.range(r.row1,r.column1,r.row2,r.column2,tick)){tick();entries.set(entry.key,entry);}
      for(const [key,result] of spillView){
        tick();if(!result.spill||result.spill.anchor.sheetId!==r.sheetId)continue;
        const row=result.spill.anchor.row+result.spill.rowOffset,column=result.spill.anchor.column+result.spill.columnOffset;
        if(row>=r.row1&&row<=r.row2&&column>=r.column1&&column<=r.column2){const coordinate=`${row}:${column}`;entries.set(coordinate,{row,column,key:coordinate});}
      }
      yield* [...entries.values()].sort((a,b)=>{tick();return a.row-b.row||a.column-b.column;});
    }
    const active = new Set<string>();
    const stack: string[] = [];
    const cycles = new Set<string>();
    const fromResult = (result: CalculationCell): CalculatedValue | PendingValue => result.state === "valid" || result.state === "error" ? result.value ?? blank : pending();
    const getCell = (sheetId: string, row: number, column: number, depth: number): CalculatedValue | PendingValue => {
      tick();
      const key=calculationKey(sheetId,row,column),reader=stack.at(-1);
      if(previewKey===key){previewCycle=true;return error('#REF!');}
      if(reader&&dynamicWorkbook){const reads=dynamicReads.get(reader)??new Set<string>();reads.add(key);dynamicReads.set(reader,reads);}
      const cell = sheets.get(sheetId)?.cells[`${row}:${column}`];
      if(cell?.value.kind==='formula')return fromResult(inPreview&&previewAffected.has(key)?calculatePreviewCell(key,depth+1):calculateCell(key,depth+1));
      const derived=spillView.get(key);
      if(derived?.spill&&(cell===undefined||cell.value.kind==='blank')){
        const anchor=derived.spill.anchor,anchorKey=calculationKey(anchor.sheetId,anchor.row,anchor.column);
        // Replacing an anchor removes its previous derived children. A
        // whole-formula preview allocates the candidate in its own model;
        // this expression-only preview must not read those old child values.
        if(anchorKey===previewKey)return blank;
        if(reader&&active.has(anchorKey)){
          for(let i=stack.indexOf(anchorKey);i<stack.length;i++)cycles.add(stack[i]!);
          return error('#REF!');
        }
        const fresh=inPreview&&previewAffected.has(anchorKey)?calculatePreviewCell(anchorKey,depth+1):calculateCell(anchorKey,depth+1);
        if(fresh.array&&derived.spill.rowOffset<fresh.array.rows&&derived.spill.columnOffset<fresh.array.columns)
          return fresh.array.values[derived.spill.rowOffset*fresh.array.columns+derived.spill.columnOffset]!;
        return fresh.state==='unsupported'||fresh.state==='stale'?pending():blank;
      }
      const v=cell?.value??blank;return v.kind==='string'&&v.phonetic?{kind:'string',value:v.value}:v;
    };
    const cubeRef=(r:Rectangle,depth:number):CubeArgument|PendingValue=>{
      const single=(row:number,col:number):CubeArgument|PendingValue=>{
        const key=calculationKey(r.sheetId,row,col),v=getCell(r.sheetId,row,col,depth+1);
        if(v.kind==='pending')return v;
        const result=inPreview&&previewAffected.has(key)?previewCache.get(key):results.get(key);
        return {value:v,...result?.state==='valid'&&result.cube?{token:result.cube}:{}};
      };
      if(r.row1===r.row2&&r.column1===r.column2)return single(r.row1,r.column1);
      if((r.row2-r.row1+1)*(r.column2-r.column1+1)>512)return {value:error('#VALUE!')};
      const items:CubeArgument[]=[];
      for(let row=r.row1;row<=r.row2;row++)for(let col=r.column1;col<=r.column2;col++){
        tick();const item=single(row,col);if('kind'in item)return item;
        if(item.value.kind==='error')return item;
        items.push(item);
      }
      return {value:blank,items};
    };
    const cubeArg=(node:FormulaNode,sheetId:string,owner:string,depth:number,environment:Environment):CubeArgument|PendingValue=>{
      tick();assert(depth<=maxDepth,'limit','Cube expression depth exceeded');
      if(node.kind==='missing')return {value:blank};
      if(node.kind==='reference'||node.kind==='range'){const r=rectangle(node,sheetId,owner);return r?cubeRef(r,depth):{value:error('#REF!')};}
      if(node.kind==='name'&&!environment.has(formulaLocalName(node.name))){
        const d=resolveDefinedName(document,node.name,sheetId);
        if(d){const ast=parseFormula(d.source);if(ast.kind==='reference'||ast.kind==='range'){const r=rectangle(ast,d.sheetId??'',owner);return r?cubeRef(r,depth):{value:error('#REF!')};}}
      }
      if(node.kind==='call'&&cubeFunctions.has(canonicalFunctionName(node.name))&&(node.explicitBuiltin||!environment.has(formulaLocalName(node.name))))return cubeCall(node,sheetId,owner,depth,environment);
      const v=evaluate(node,sheetId,owner,depth+1,environment);
      if(v.kind==='pending')return v;
      if(v.kind==='range-value')return cubeRef(v.range,depth);
      if(v.kind==='array-value'){
        if(v.array.values.length>512)return {value:error('#VALUE!')};
        const failed=v.array.values.find(x=>x.kind==='error');if(failed)return {value:failed};
        return {value:blank,items:v.array.values.map(value=>({value}))};
      }
      return {value:scalar(v) as CalculatedValue};
    };
    const cubeCall=(node:Extract<FormulaNode,{kind:'call'}>,sheetId:string,owner:string,depth:number,environment:Environment):CubeArgument|PendingValue=>{
      tick();assert(depth<=maxDepth,'limit','Cube expression depth exceeded');
      const args:CubeArgument[]=[];
      for(const a of node.args){
        const value=cubeArg(a,sheetId,owner,depth+1,environment);
        if('kind'in value)return value;args.push(value);
      }
      const result=cubeContext.call(canonicalFunctionName(node.name),args);
      if('unsupported'in result)return pending('unsupported-syntax','unsupported');
      if(result.token&&formulaEntries.get(owner)?.parsed.ast===node)(inPreview?previewCubeTargets:cubeTargets).set(owner,result.token);
      return result;
    };
    const scalar=(value:EvaluationValue):CalculatedValue|PendingValue=>{
      if(value.kind==='range-value'&&value.dynamicReference&&value.range.row1===value.range.row2&&value.range.column1===value.range.column2)return getCell(value.range.sheetId,value.range.row1,value.range.column1,stack.length);
      return baseScalar(value);
    };
    const materialize=(value:EvaluationValue,depth:number):CalculationArray|PendingValue=>{
      if(value.kind==='pending')return value;
      if(value.kind==='array-value')return value.array;
      if(value.kind==='lambda-value')return {rows:1,columns:1,values:[error('#CALC!')]};
      if(value.kind!=='range-value')return {rows:1,columns:1,values:[value]};
      const r=value.range,rows=rowCount(r),columns=columnCount(r),values:CalculatedValue[]=[];
      checkArraySize(rows,columns,maxArrayCells);
      for(let row=r.row1;row<=r.row2;row++)for(let column=r.column1;column<=r.column2;column++){
        tick();const cell=getCell(r.sheetId,row,column,depth+1);if(cell.kind==='pending')return cell;values.push(cell);
      }
      return {rows,columns,values};
    };
    const gridView=(value:EvaluationValue,depth:number):{rows:number;columns:number;get:(row:number,column:number)=>CalculatedValue|PendingValue;range?:Rectangle}|PendingValue=>{
      if(value.kind==='pending')return value;
      if(value.kind==='range-value'){
        const range=value.range;return {rows:rowCount(range),columns:columnCount(range),range,get:(r,c)=>getCell(range.sheetId,range.row1+r,range.column1+c,depth+1)};
      }
      if(value.kind==='array-value')return {rows:value.array.rows,columns:value.array.columns,get:(r,c)=>value.array.values[r*value.array.columns+c]!};
      return {rows:1,columns:1,get:()=>value.kind==='lambda-value'?error('#CALC!'):value};
    };
    const lift=(values:readonly EvaluationValue[],depth:number,operation:(values:readonly CalculatedValue[])=>CalculatedValue|PendingValue):EvaluationValue=>{
      const grids:CalculationArray[]=[];
      for(const value of values){const grid=materialize(value,depth);if('kind'in grid)return grid;grids.push(grid);}
      if(!values.some(value=>value.kind==='array-value'||value.kind==='range-value'))return operation(grids.map(grid=>grid.values[0]!));
      const rows=Math.max(...grids.map(grid=>grid.rows)),columns=Math.max(...grids.map(grid=>grid.columns)),output:CalculatedValue[]=[];
      checkArraySize(rows,columns,maxArrayCells);
      for(let r=0;r<rows;r++)for(let c=0;c<columns;c++){
        tick();const item=operation(grids.map(grid=>arrayAt(grid,r,c)));if(item.kind==='pending')return item;output.push(item);
      }
      return asArrayValue({rows,columns,values:output});
    };
    const emptyEnvironment:Environment=new Map();
    const readBinding=(binding:Binding):EvaluationValue=>{
      if(binding.value!==undefined)return binding.value;
      if(binding.reading)return error('#NUM!');
      binding.reading=true;
      try{binding.value=binding.read!();return binding.value;}finally{binding.reading=false;}
    };
    // Host stacks differ between Node/Electron and OSes. The invocation cap is
    // independent from AST/dependency depth and is restored on all exits.
    let lambdaDepth=0;
    const enterLambda=()=>{
      assert(lambdaDepth<Math.min(maxDepth,64),'limit','LAMBDA invocation depth exceeded');
      lambdaDepth++;
    };
    const invokeLambdaValues=(callee:LambdaValue,args:readonly EvaluationValue[],sheetId:string,owner:string,depth:number):EvaluationValue=>{
      tick();
      if(args.length!==callee.parameters.length)return error('#VALUE!');
      enterLambda();
      try{
        const scope=new Map(callee.environment);
        for(let i=0;i<args.length;i++){tick();const value=args[i]!;if(value.kind==='pending')return value;scope.set(callee.parameters[i]!,{value});}
        return evaluate(callee.body,callee.sheetId,owner,depth+1,scope);
      }finally{lambdaDepth--;}
    };
    const callLambda=(callee:EvaluationValue,args:readonly FormulaNode[],sheetId:string,owner:string,depth:number,environment:Environment):EvaluationValue=>{
      if(callee.kind==='pending'||callee.kind==='error')return callee;
      if(callee.kind!=='lambda-value'||args.length!==callee.parameters.length)return error('#VALUE!');
      enterLambda();
      try{
        const scope=new Map(callee.environment);
        for(let i=0;i<args.length;i++){
          const arg=args[i]!;
          const omitted=arg.kind==='missing'||arg.kind==='name'&&environment.get(formulaLocalName(arg.name))?.omitted===true;
          const value=omitted?num(0):evaluate(arg,sheetId,owner,depth+1,environment);
          if(value.kind==='pending')return value;
          scope.set(callee.parameters[i]!,{value,...omitted?{omitted:true as const}:{}});
        }
        return evaluate(callee.body,callee.sheetId,owner,depth+1,scope);
      }finally{lambdaDepth--;}
    };
    // Keep the extended family out of the recursive evaluator's large stack frame.
    const evaluateM37=(extension:NonNullable<ReturnType<typeof M37_BY_NAME.get>>|M47Function|M48Function|M50Function|M52Function|M52FinanceFunction,args:readonly FormulaNode[],sheetId:string,owner:string,depth:number,environment:Environment):EvaluationValue=>{
      const name=extension.name,n=args.length,isM47=M47_BY_NAME.has(name),isM48=M48_BY_NAME.has(name),isM50=M50_BY_NAME.has(name),isM52=M52_BY_NAME.has(name),isM52Finance=M52_FINANCE_BY_NAME.has(name);
      if(n<extension.min||n>extension.max)return error('#VALUE!');
      for(let i=0;i<extension.min;i++)if(args[i]?.kind==='missing'){
        // PV/FV/NPER permit omitted periodic payments when the other balance is supplied.
        if((name==='DCOUNT'||name==='DCOUNTA')&&i===1||name==='RATE'&&i===1&&args[3]&&args[3].kind!=='missing')continue;
        if(name==='ACCRINT'&&i===4)continue;
        if((name==='PV'||name==='FV')&&i===2&&args[3]&&args[3].kind!=='missing'||name==='NPER'&&i===1&&args[3]&&args[3].kind!=='missing')continue;
        return error('#VALUE!');
      }
      const finish=(value:M37Result):CalculatedValue|PendingValue=>value.kind==='unsupported'?pending('unsupported-syntax','unsupported'):value;
      if(extension.mode==='scalar'){
        const values:EvaluationValue[]=[];
        for(const arg of args){const value=arg.kind==='missing'?blank:evaluate(arg,sheetId,owner,depth+1,environment);if(value.kind==='pending')return value;values.push(value);}
        const operation=(items:readonly CalculatedValue[])=>finish((isM52Finance?evaluateM52Finance:isM50?evaluateM50Scalar:isM48?evaluateM48Scalar:isM47?evaluateM47Scalar:evaluateM37Scalar)(name,items.map((v,i)=>args[i]!.kind==='missing'?undefined:v),document.dateSystem??'1900',tick));
        return lift(values,depth,operation);
      }
      const inputs:M47Input[]=[];
      for(const [i,arg]of args.entries()){
        if(arg.kind==='missing'){inputs.push({value:undefined,reference:false});continue;}
        const value=evaluate(arg,sheetId,owner,depth+1,environment);if(value.kind==='pending')return value;
        if(isM47&&extension.category==='database'&&i===2&&value.kind==='range-value'){
          const r=value.range;for(const entry of rangeEntries(r)){tick();if(sheets.get(r.sheetId)?.cells[entry.row+':'+entry.column]?.value.kind==='formula')return pending('unsupported-syntax','unsupported');}
        }
        if(!(isM52?m52Collection(name,i):isM48?m48Collection(name,i):isM47?m47Collection(name,i):m37Collection(name,i))){
          const v=scalar(value);if(v.kind==='pending')return v;inputs.push({value:v,reference:arg.kind==='reference'});continue;
        }
        if(value.kind==='range-value'){
          if(isM52?m52Dense(name,i):isM48?m48Dense(name,i):isM47?m47Dense(name,i):m37IsPaired(name)){
            const array=materialize(value,depth);if('kind'in array)return array;
            inputs.push({values:array.values,reference:true,rows:array.rows,columns:array.columns});
          }else{
            const r=value.range,values:CalculatedValue[]=[];
            for(const item of rangeEntries(r)){
              tick();const v=getCell(r.sheetId,item.row,item.column,depth+1);
              if(v.kind==='pending')return v;
              assert(values.length<maxArrayCells,'limit','Function input budget exceeded');values.push(v);
            }
            inputs.push({values,reference:true});
          }
        }else if(value.kind==='array-value')inputs.push({values:value.array.values,reference:true,rows:value.array.rows,columns:value.array.columns});
        else{const v=scalar(value);if(v.kind==='pending')return v;inputs.push({value:v,reference:arg.kind==='reference'});}
      }
      return finish(isM52?evaluateM52Range(name,inputs,tick):isM48?evaluateM48Range(name,inputs,tick):isM47?evaluateM47Range(name,inputs,document.dateSystem??'1900',tick,v=>{const c=compileCriterion(v,tick);return typeof c==='function'?c:undefined;}):evaluateM37Range(name,inputs,document.dateSystem??'1900',tick));
    };
    const liftedFunctions=new Set(['ABS','ROUND','NOT','INT','MOD','ROUNDUP','ROUNDDOWN','TRUNC','SIGN','SQRT','POWER','LEN','LEFT','RIGHT','MID','UPPER','LOWER','TRIM','EXACT','SUBSTITUTE','REPLACE','FIND','SEARCH','REPT','ISNUMBER','ISTEXT','ISLOGICAL','ISBLANK','ISERROR','ISERR','ISNA','ISNONTEXT','N','T','ERROR.TYPE','ISEVEN','ISODD','IFS','SWITCH',...DATE_FUNCTIONS]);
    const nameAsts=new Map<string,FormulaNode>();
    const activeNames=new Set<string>();
    const namedLambdaCall=(ast:FormulaNode,sheetId:string):boolean=>{
      if(ast.kind!=='call'||ast.explicitBuiltin||isSupportedFunction(ast.name))return false;
      const d=resolveDefinedName(document,ast.name,sheetId);if(!d)return false;
      let body=nameAsts.get(definedNameKey(d));if(!body){body=parseFormula(d.source);nameAsts.set(definedNameKey(d),body);}
      return body.kind==='call'&&canonicalFunctionName(body.name)==='LAMBDA';
    };
    const evaluateDefined=(d:DefinedName,owner:string,depth:number):EvaluationValue=>{
      tick();assert(depth<=maxDepth,'limit','Defined name depth exceeded');
      const key=definedNameKey(d);
      if(activeNames.has(key))return error('#REF!');
      let ast=nameAsts.get(key);if(!ast){ast=parseFormula(d.source,{cancellation:options.cancellation});nameAsts.set(key,ast);}
      activeNames.add(key);
      try{return evaluate(ast,d.sheetId??'',owner,depth+1,emptyEnvironment);}
      finally{activeNames.delete(key);}
    };
    const volatileValue=(name:string,node:Extract<FormulaNode,{kind:'call'}>,sheetId:string,owner:string,depth:number,environment:Environment):EvaluationValue=>{
      const args=node.args;
      if(name==='RANDARRAY'){
        if(args.length>5)return error('#VALUE!');
        const numbers:number[]=[];
        for(let i=0;i<4;i++){
          if(!args[i]||args[i]!.kind==='missing'){numbers.push(i===2?0:1);continue;}
          const v=scalar(evaluate(args[i]!,sheetId,owner,depth+1,environment));
          if(v.kind==='pending'||v.kind==='error')return v;
          const n=numeric(v);if(typeof n!=='number')return n;numbers.push(n);
        }
        const [rawRows,rawCols,lo,hi]=numbers as [number,number,number,number];
        const rows=Math.trunc(rawRows),columns=Math.trunc(rawCols);
        if(!Number.isSafeInteger(rows)||!Number.isSafeInteger(columns)||rows<1||columns<1||lo>=hi)return error('#VALUE!');
        if(rows>maxRows||columns>maxColumns)return error('#NUM!');
        let whole=false;
        if(args[4]&&args[4]!.kind!=='missing'){
          const v=scalar(evaluate(args[4]!,sheetId,owner,depth+1,environment));if(v.kind==='pending')return v;
          const b=logical(v);if(typeof b!=='boolean')return b;whole=b;
        }
        const a=whole?Math.ceil(lo):lo,b=whole?Math.floor(hi):hi,width=b-a+(whole?1:0);
        if(a>b||!Number.isFinite(width)||whole&&![a,b,width].every(Number.isSafeInteger))return error('#VALUE!');
        checkArraySize(rows,columns,maxArrayCells);
        const values:CalculatedValue[]=[];
        for(let i=0;i<rows*columns;i++){
          tick();const r=draw(owner,node);values.push(num(whole?a+Math.min(width-1,Math.floor(r*width)):a+r*width));
        }
        return asArrayValue({rows,columns,values});
      }
      if(name==='RANDBETWEEN'){
        if(args.length!==2||args.some(a=>a.kind==='missing'))return error('#VALUE!');
        const values:number[]=[];
        for(const arg of args){
          const v=scalar(evaluate(arg,sheetId,owner,depth+1,environment));if(v.kind==='pending'||v.kind==='error')return v;
          const n=numeric(v);if(typeof n!=='number')return n;values.push(n);
        }
        const lo=Math.ceil(values[0]!),hi=Math.floor(values[1]!),width=hi-lo+1;
        if(lo>hi||![lo,hi,width].every(Number.isSafeInteger))return error('#NUM!');
        return num(lo+Math.min(width-1,Math.floor(draw(owner,node)*width)));
      }
      if(args.length!==0)return error('#VALUE!');
      if(name==='RAND')return num(draw(owner,node));
      if(!wallTime){wallTime=new Date((options.wallClock??Date.now)());assert(Number.isFinite(wallTime.getTime()),'invalid','Invalid calculation wall clock');}
      const day=evaluateDateFunction('DATE',[num(wallTime.getFullYear()),num(wallTime.getMonth()+1),num(wallTime.getDate())],document.dateSystem??'1900');
      if(!day||day.kind==='unsupported')return pending('unsupported-syntax','unsupported');
      if(day.kind!=='number'||name==='TODAY')return day;
      const fraction=(wallTime.getHours()*3600000+wallTime.getMinutes()*60000+wallTime.getSeconds()*1000+wallTime.getMilliseconds())/86400000;
      return num(day.value+fraction);
    };
    // Reference-returning functions are restricted to this workbook and to
    // single rectangular A1/R1C1 references. Never evaluate ref_text as a formula.
    const parseR1C1=(text:string,owner:string):FormulaReference|FormulaRange|undefined=>{
      const prefix=/^(?:'((?:[^']|'')+)'|([\p{L}\p{N}_.]+))!/u.exec(text);
      const sheet=prefix?(prefix[1]?.replaceAll("''","'")??prefix[2]):undefined;
      const body=prefix?text.slice(prefix[0].length):text;
      const parts=body.split(':');if(parts.length>2)return;
      const anchor=formulaEntries.get(owner)??(inPreview&&previewKey?(()=>{const [row,column]=previewKey.split('!')[1]!.split(':').map(Number);return {row:row!,column:column!};})():undefined);
      const parse=(part:string):FormulaReference|undefined=>{
        const match=/^R(\[[+-]?\d+\]|[1-9]\d*)?C(\[[+-]?\d+\]|[1-9]\d*)?$/i.exec(part);
        if(!match)return;
        const coord=(v:string|undefined,origin:number|undefined):{value:number;absolute:boolean}|undefined=>{
          if(v&&!v.startsWith('[')){const value=Number(v);return Number.isSafeInteger(value)?{value,absolute:true}:undefined;}
          if(origin===undefined)return;
          const value=origin+(v?Number(v.slice(1,-1)):0);return Number.isSafeInteger(value)?{value,absolute:false}:undefined;
        };
        const row=coord(match[1],anchor?.row),column=coord(match[2],anchor?.column);
        if(!row||!column||row.value<1||row.value>maxRows||column.value<1||column.value>maxColumns)return;
        return {kind:'reference',...(sheet===undefined?{}:{sheet}),row:row.value,column:column.value,rowAbsolute:row.absolute,columnAbsolute:column.absolute};
      };
      const start=parse(parts[0]!);if(!start)return;
      if(parts.length===1)return start;
      const end=parse(parts[1]!);if(!end)return;
      return {kind:'range',start,end};
    };
    const dynamicReference=(name:string,args:readonly FormulaNode[],sheetId:string,owner:string,depth:number,environment:Environment):EvaluationValue=>{
      const invalid=()=>error('#REF!');
      const argument=(i:number)=>scalar(evaluate(args[i]!,sheetId,owner,depth+1,environment));
      const isMissing=(i:number)=>!args[i]||args[i]!.kind==='missing';
      const result=(r:Rectangle):EvaluationValue=>r.row1<1||r.column1<1||r.row2>maxRows||r.column2>maxColumns?invalid():{kind:'range-value',range:r,dynamicReference:true};
      const asReference=(node:FormulaNode):Rectangle|ErrorValue|PendingValue=>{
        if(node.kind==='reference'||node.kind==='range')return rectangle(node,sheetId,owner)??invalid();
        if(node.kind==='name'&&!environment.has(formulaLocalName(node.name))){
          const d=resolveDefinedName(document,node.name,sheetId);
          if(!d)return invalid();
          const ast=parseFormula(d.source);
          if(ast.kind==='reference'||ast.kind==='range')return rectangle(ast,d.sheetId??'',owner)??invalid();
          return error('#VALUE!');
        }
        if(node.kind==='call'&&['INDIRECT','OFFSET'].includes(canonicalFunctionName(node.name))){
          const v=evaluate(node,sheetId,owner,depth+1,environment);
          return v.kind==='range-value'?v.range:v.kind==='error'||v.kind==='pending'?v:error('#VALUE!');
        }
        return error('#VALUE!');
      };
      if(name==='INDIRECT'){
        if(args.length<1||args.length>2||isMissing(0))return error('#VALUE!');
        const ref=argument(0);if(ref.kind==='pending'||ref.kind==='error')return ref;
        let a1=true;
        if(!isMissing(1)){const mode=argument(1);if(mode.kind==='pending'||mode.kind==='error')return mode;const b=logical(mode);if(typeof b!=='boolean')return b;a1=b;}
        if(ref.kind!=='string'||!ref.value||ref.value.length>8191)return invalid();
        // The parser is a tokenizer here, not an evaluator. No arbitrary
        // calls, external workbooks, unions or executable text are admitted.
        if(!a1){const ast=parseR1C1(ref.value,owner);if(!ast)return invalid();const r=asReference(ast);return 'kind'in r?r:result(r);}
        let ast:FormulaNode;
        try{ast=parseFormula('='+ref.value,{cancellation:options.cancellation});}
        catch(failure){if(failure instanceof OfficeError&&['unsupported','invalid'].includes(failure.code))return invalid();throw failure;}
        if(ast.kind!=='reference'&&ast.kind!=='range'&&ast.kind!=='name')return invalid();
        const r=asReference(ast);return 'kind'in r?r:result(r);
      }
      if(args.length<3||args.length>5||isMissing(0)||isMissing(1)||isMissing(2))return error('#VALUE!');
      const base=asReference(args[0]!);if('kind'in base)return base;
      const values:number[]=[];
      for(let i=1;i<5;i++){
        if(isMissing(i)){values.push(i===3?rowCount(base):columnCount(base));continue;}
        const value=argument(i);if(value.kind==='pending'||value.kind==='error')return value;
        const n=numeric(value);if(typeof n!=='number')return n;
        if(!Number.isSafeInteger(Math.trunc(n)))return invalid();values.push(Math.trunc(n));
      }
      const [rows,cols,height,width]=values as [number,number,number,number];
      if(height<=0||width<=0)return error('#VALUE!');
      const row1=base.row1+rows,column1=base.column1+cols;
      return result({...base,row1,column1,row2:row1+height-1,column2:column1+width-1,owner});
    };
    const evaluateReferenceFunction=(name:string,args:readonly FormulaNode[],sheetId:string,owner:string,depth:number,environment:Environment):EvaluationValue=>{
      const spec=M48_BY_NAME.get(name)!;
      if(args.length<spec.min||args.length>spec.max)return error('#VALUE!');
      let arg:FormulaNode|undefined=args[0],argSheet=sheetId;
      if(arg?.kind==='missing')arg=undefined;
      if(!arg){
        if(name==='SHEETS')return num(document.sheets.length);
        if(name==='SHEET'){const i=document.sheets.findIndex(s=>s.id===sheetId);return i<0?error('#VALUE!'):num(i+1);}
        if(name==='ROW'||name==='COLUMN'){
          const pos=formulaEntries.get(owner);
          if(pos)return num(name==='ROW'?pos.row:pos.column);
          if(inPreview&&previewKey){const [r,c]=previewKey.split('!')[1]!.split(':').map(Number);return num(name==='ROW'?r!:c!);}
          return pending('unsupported-syntax','unsupported');
        }
        return error('#VALUE!');
      }
      if(arg.kind==='name'){
        if(environment.has(formulaLocalName(arg.name)))return pending('unsupported-syntax','unsupported');
        const d=resolveDefinedName(document,arg.name,sheetId);
        if(!d)return pending('unsupported-syntax','unsupported');
        arg=parseFormula(d.source);argSheet=d.sheetId??'';
        if(arg.kind!=='reference'&&arg.kind!=='range')return pending('unsupported-syntax','unsupported');
      }
      let dynamicRange:Rectangle|undefined;
      if(arg.kind==='call'&&['INDIRECT','OFFSET'].includes(canonicalFunctionName(arg.name))){
        const v=evaluate(arg,argSheet,owner,depth+1,environment);
        if(v.kind==='pending')return v;
        if(v.kind==='error')return ['ISREF','ISFORMULA'].includes(name)?bool(false):v;
        if(v.kind==='range-value')dynamicRange=v.range;
      }
      if(dynamicRange||arg.kind==='reference'||arg.kind==='range'){
        const r=dynamicRange??(arg.kind==='reference'||arg.kind==='range'?rectangle(arg,argSheet,owner):undefined);
        if(!r)return name==='ISREF'||name==='ISFORMULA'?bool(false):error('#REF!');
        if(name==='ISREF')return bool(true);
        if(name==='AREAS'||name==='SHEETS')return num(1);
        if(name==='SHEET')return num(document.sheets.findIndex(s=>s.id===r.sheetId)+1);
        if(name==='ROWS')return num(rowCount(r));
        if(name==='COLUMNS')return num(columnCount(r));
        if(name==='ISFORMULA'){
          const rows=rowCount(r),columns=columnCount(r);checkArraySize(rows,columns,maxArrayCells);
          const values:CalculatedValue[]=[];
          for(let row=r.row1;row<=r.row2;row++)for(let col=r.column1;col<=r.column2;col++){tick();values.push(bool(sheets.get(r.sheetId)?.cells[row+':'+col]?.value.kind==='formula'));}
          return values.length===1?values[0]!:asArrayValue({rows,columns,values});
        }
        const rows=name==='ROW'?rowCount(r):1,columns=name==='COLUMN'?columnCount(r):1;
        checkArraySize(rows,columns,maxArrayCells);const values:CalculatedValue[]=[];
        for(let i=0;i<rows*columns;i++){tick();values.push(num((name==='ROW'?r.row1:r.column1)+i));}
        return values.length===1?values[0]!:asArrayValue({rows,columns,values});
      }
      // Spill shape needs real recalculation; this profile only represents
      // literal rectangular references and ordinary value/array expressions.
      if(arg.kind==='spill')return pending('unsupported-syntax','unsupported');
      if(name==='ISREF'||name==='ISFORMULA'){
        // Reference-returning functions require separate native ref semantics.
        if(arg.kind==='call'||arg.kind==='invoke')return pending('unsupported-syntax','unsupported');
        return bool(false);
      }
      if(name==='ROW'||name==='COLUMN'||name==='AREAS')return error('#VALUE!');
      const value=evaluate(arg,sheetId,owner,depth+1,environment);if(value.kind==='pending'||value.kind==='error')return value;
      if(name==='ROWS'||name==='COLUMNS'){const grid=gridView(value,depth);if('kind'in grid)return grid;return num(name==='ROWS'?grid.rows:grid.columns);}
      if(name==='SHEET'){const v=scalar(value);if(v.kind==='pending'||v.kind==='error')return v;if(v.kind!=='string')return error('#VALUE!');const id=names.get(v.value.toLowerCase());return id?num(document.sheets.findIndex(s=>s.id===id)+1):error('#N/A');}
      return error('#VALUE!');
    };
    const evaluateNode = (node: FormulaNode, sheetId: string, owner: string, depth: number, environment:Environment=emptyEnvironment, noLift=false): EvaluationValue => {
      tick();
      assert(depth <= maxDepth, "limit", "Formula evaluation depth exceeded");
      if (node.kind === "number" || node.kind === "string" || node.kind === "boolean" || node.kind === "error") return node;
      if (node.kind === "missing") return num(0);
      if(node.kind==='name'){const binding=environment.get(formulaLocalName(node.name));if(binding)return readBinding(binding);const d=resolveDefinedName(document,node.name,sheetId);return d?evaluateDefined(d,owner,depth+1):pending('unsupported-syntax','unsupported');}
      if(node.kind==='invoke')return callLambda(evaluate(node.callee,sheetId,owner,depth+1,environment),node.args,sheetId,owner,depth+1,environment);
      if(node.kind==='array'){
        const values:CalculatedValue[]=[];
        for(const row of node.rows)for(const item of row){tick();const value=scalar(evaluate(item,sheetId,owner,depth+1,environment));if(value.kind==='pending')return value;values.push(value);}
        checkArraySize(node.rows.length,node.rows[0]!.length,maxArrayCells);
        return asArrayValue({rows:node.rows.length,columns:node.rows[0]!.length,values});
      }
      if(node.kind==='spill'){
        const target=resolve(node.reference,sheetId);if(!target)return error('#REF!');
        const key=calculationKey(target,node.reference.row,node.reference.column);
        if(previewKey===key){previewCycle=true;return error('#REF!');}
        if(!formulaEntries.has(key))return error('#REF!');
        if(dynamicWorkbook&&!inPreview){const reads=dynamicReads.get(owner)??new Set<string>();reads.add(key);dynamicReads.set(owner,reads);}
        const result=inPreview&&previewAffected.has(key)?calculatePreviewCell(key,depth+1):calculateCell(key,depth+1);
        if(result.state==='unsupported'||result.state==='stale')return pending();
        return result.array?asArrayValue(result.array):result.value?.kind==='error'?result.value:error('#REF!');
      }
      if (node.kind === "reference") {
        const target = resolve(node, sheetId);
        return target ? getCell(target, node.row, node.column, depth) : error("#REF!");
      }
      if (node.kind === "range") {
        const range = rectangle(node, sheetId, owner);
        return range ? { kind: "range-value", range } : error("#REF!");
      }
      if (node.kind === "unary") {
        const value=evaluate(node.operand,sheetId,owner,depth+1,environment),operator=node.operator;
        return lift([value],depth,([value])=>{
          const number=numeric(value!);if(typeof number!=='number')return number;
          return num(operator==='-'?-number:operator==='%'?number/100:number);
        });
      }
      if (node.kind === "binary") {
        const left=evaluate(node.left,sheetId,owner,depth+1,environment),operator=node.operator;
        if(left.kind==='pending')return left;
        const right=evaluate(node.right,sheetId,owner,depth+1,environment);
        return lift([left,right],depth,([left,right])=>{
        if(left!.kind==='error')return left!;if(right!.kind==='error')return right!;
        if (operator === "&") {
          const text = textValue(left!) + textValue(right!);
          return text.length > 32767 ? error("#VALUE!") : { kind: "string", value: text };
        }
        if (["=", "<>", "<", ">", "<=", ">="].includes(operator)) {
          const c = comparison(left!, right!);
          return bool(operator === "=" ? c === 0 : operator === "<>" ? c !== 0 : operator === "<" ? c < 0 : operator === ">" ? c > 0 : operator === "<=" ? c <= 0 : c >= 0);
        }
        const a = numeric(left!), b = numeric(right!);
        if (typeof a !== "number") return a;
        if (typeof b !== "number") return b;
        if (operator === "/" && b === 0) return error("#DIV/0!");
        if (operator === "^" && a === 0 && b < 0) return error("#DIV/0!");
        if (operator === "^" && a === 0 && b === 0) return error("#NUM!");
        return num(operator === "+" ? a + b : operator === "-" ? a - b : operator === "*" ? a * b : operator === "/" ? a / b : a ** b);
        });
      }
      const local=!node.explicitBuiltin?environment.get(formulaLocalName(node.name)):undefined;
      if(local)return callLambda(readBinding(local),node.args,sheetId,owner,depth,environment);
      const defined=!node.explicitBuiltin&&!isSupportedFunction(node.name)?resolveDefinedName(document,node.name,sheetId):undefined;
      if(defined)return callLambda(evaluateDefined(defined,owner,depth+1),node.args,sheetId,owner,depth,environment);
      const requestedName = canonicalFunctionName(node.name);
      if (!isSupportedFunction(requestedName)) return pending("unknown-function", "unsupported");
      const name = statisticAliases[requestedName] ?? requestedName;
      if(name==='RTD'){
        const args:CalculatedValue[]=[];
        for(const arg of node.args){
          if(arg.kind==='missing'){args.push(blank);continue;}
          const v=scalar(evaluate(arg,sheetId,owner,depth+1,environment));if(v.kind==='pending'||v.kind==='error')return v;args.push(v);
        }
        const result=lookupLocalRtd(args,readLocalRange,tick);return result.kind==='unsupported'?pending('unsupported-syntax','unsupported'):result;
      }
      if(cubeFunctions.has(name)){const v=cubeCall(node,sheetId,owner,depth+1,environment);return 'kind'in v?v:v.value;}
      if(name==='ECMA.CEILING'){
        if(node.args.length!==2||node.args.some(a=>a.kind==='missing'))return error('#VALUE!');
        const values=node.args.map(arg=>evaluate(arg,sheetId,owner,depth+1,environment));
        return lift(values,depth,items=>{
          const v=evaluateM47Scalar('CEILING',items,document.dateSystem??'1900',tick);
          return v.kind==='unsupported'?pending('unsupported-syntax','unsupported'):v;
        });
      }
      if(name==='HYPERLINK'){
        const args=node.args;
        if(args.length<1||args.length>2||args[0]!.kind==='missing')return error('#VALUE!');
        const target=scalar(evaluate(args[0]!,sheetId,owner,depth+1,environment));if(target.kind==='pending'||target.kind==='error')return target;
        if(target.kind!=='string')return error('#VALUE!');
        const friendly=args[1]&&args[1].kind!=='missing'?scalar(evaluate(args[1],sheetId,owner,depth+1,environment)):target;
        if(friendly.kind==='pending'||friendly.kind==='error')return friendly;
        // Only direct top-level links become actionable. No nested formula,
        // protected hidden source, stale cache or arbitrary scheme can open.
        const entry=formulaEntries.get(owner);
        if(entry?.parsed.ast===node&&!hiddenFormulaSets.get(sheetId)?.has(entry.row+':'+entry.column)){
          const link=resolveHyperlink(document,sheetId,target.value);
          if(link)hyperlinkTargets.set(owner,Object.freeze(link));
        }
        return friendly;
      }
      if(name==='INFO'){
        if(node.args.length!==1||node.args[0]!.kind==='missing')return error('#VALUE!');
        const v=scalar(evaluate(node.args[0]!,sheetId,owner,depth+1,environment));
        if(v.kind==='pending'||v.kind==='error')return v;if(v.kind!=='string')return error('#VALUE!');
        const type=v.value.toLowerCase();
        if(type==='recalc')return {kind:'string',value:'Automatic'};
        if(['memavail','memused','totmem'].includes(type))return error('#N/A');
        if(['directory','numfile','origin','osversion','release','system'].includes(type))return pending('unsupported-syntax','unsupported');
        return error('#VALUE!');
      }
      if(name==='FILTERXML'){
        if(node.args.length!==2||node.args.some(a=>a.kind==='missing'))return error('#VALUE!');
        const a=scalar(evaluate(node.args[0]!,sheetId,owner,depth+1,environment)),b=scalar(evaluate(node.args[1]!,sheetId,owner,depth+1,environment));
        if(a.kind==='pending'||a.kind==='error')return a;if(b.kind==='pending'||b.kind==='error')return b;
        if(a.kind!=='string'||b.kind!=='string')return error('#VALUE!');
        const v=filterXml(a.value,b.value,tick,maxArrayCells);
        return 'kind'in v?v.kind==='unsupported'?pending('unsupported-syntax','unsupported'):v:asArrayValue(v);
      }
      if(name==='ISOMITTED'){
        if(node.args.length!==1||node.args[0]!.kind==='missing')return error('#VALUE!');
        const arg=node.args[0]!;
        if(arg.kind==='name'){
          const binding=environment.get(formulaLocalName(arg.name));
          if(binding)return bool(binding.omitted===true);
          return resolveDefinedName(document,arg.name,sheetId)?bool(false):pending('unsupported-syntax','unsupported');
        }
        // Direct supplied values are not omitted. Compound expressions
        // that may propagate missing arguments need reference comparison.
        if(['number','string','boolean','error','reference','range','array'].includes(arg.kind))return bool(false);
        return pending('unsupported-syntax','unsupported');
      }
      if(name==='TRUE'||name==='FALSE'||name==='NA'){
        if(node.args.length!==0)return error('#VALUE!');
        return name==='NA'?error('#N/A'):bool(name==='TRUE');
      }
      if(volatileFunctions.has(name))return volatileValue(name,node,sheetId,owner,depth,environment);
      if(name==='INDIRECT'||name==='OFFSET')return dynamicReference(name,node.args,sheetId,owner,depth,environment);
      if(['ASC','JIS','DBCS','BAHTTEXT','LENB','LEFTB','RIGHTB','MIDB','FINDB','SEARCHB','REPLACEB'].includes(name)){
        const args=node.args,n=args.length;
        const search=name==='FINDB'||name==='SEARCHB',side=name==='LEFTB'||name==='RIGHTB';
        if(search?n<2||n>3:side?n<1||n>2:name==='MIDB'?n!==3:name==='REPLACEB'?n!==4:n!==1)return error('#VALUE!');
        if(args[0]?.kind==='missing')return error('#VALUE!');
        const values=args.map(arg=>evaluate(arg,sheetId,owner,depth+1,environment));
        return lift(values,depth,items=>{
          for(const v of items)if(v.kind==='error')return v;
          const text=(i:number)=>textValue(items[i]!);
          const integer=(i:number,fallback:number)=>{
            if(i>=items.length||args[i]?.kind==='missing')return fallback;
            const x=numeric(items[i]!);return typeof x==='number'?Math.trunc(x):x;
          };
          const out=(value:string):CalculatedValue=>value.length<=32767?{kind:'string',value}:error('#VALUE!');
          if(name==='ASC'||name==='JIS'||name==='DBCS')return out(convertWidth(text(0),name!=='ASC',tick));
          if(name==='BAHTTEXT'){
            const x=numeric(items[0]!);if(typeof x!=='number')return x;
            const result=bahtText(x);return result===undefined?pending('unsupported-syntax','unsupported'):out(result);
          }
          // DBCS byte counts depend on Excel editing language, which XLSX
          // does not persist reliably. ASCII is identical in all profiles.
          const s=text(0);
          if(!/^[\x00-\x7f]*$/.test(s)||search&&!/^[\x00-\x7f]*$/.test(text(1))||name==='REPLACEB'&&!/^[\x00-\x7f]*$/.test(text(3)))return pending('unsupported-syntax','unsupported');
          if(name==='LENB')return num(s.length);
          if(search){
            const start=integer(2,1);if(typeof start!=='number')return start;
            const hay=text(1);
            if(start<1||start>hay.length+Number(!s.length))return error('#VALUE!');
            if(name==='SEARCHB'&&/[*?~]/.test(s)){
              const matcher=wildcardMatcher(s,tick,true);
              for(let i=start-1;i<hay.length;i++){for(let j=i;j<hay.length;j++)tick();if(matcher(hay.slice(i)))return num(i+1);}
              return error('#VALUE!');
            }
            const pos=(name==='SEARCHB'?hay.toUpperCase():hay).indexOf(name==='SEARCHB'?s.toUpperCase():s,start-1);
            return pos<0?error('#VALUE!'):num(pos+1);
          }
          const first=integer(1,1);if(typeof first!=='number')return first;
          if(side)return first<0?error('#VALUE!'):out(name==='LEFTB'?s.slice(0,first):s.slice(Math.max(0,s.length-first)));
          const count=integer(2,0);if(typeof count!=='number')return count;
          if(first<1||count<0)return error('#VALUE!');
          return out(name==='MIDB'?s.slice(first-1,first-1+count):s.slice(0,first-1)+text(3)+s.slice(first-1+count));
        });
      }
      if(['BESSELJ','BESSELI','BESSELK','BESSELY'].includes(name)){
        if(node.args.length!==2||node.args.some(a=>a.kind==='missing'))return error('#VALUE!');
        const values=node.args.map(arg=>evaluate(arg,sheetId,owner,depth+1,environment));
        return lift(values,depth,items=>{
          const x=numeric(items[0]!),n=numeric(items[1]!);if(typeof x!=='number')return x;if(typeof n!=='number')return n;
          const result=bessel(name,x,n,tick);return result.kind==='unsupported'?pending('unsupported-syntax','unsupported'):result;
        });
      }
      if(name==='CELL'||name==='GETPIVOTDATA'){
        const args=node.args,n=args.length,pivot=name==='GETPIVOTDATA';
        if(pivot?n<2||n>254||n%2!==0:n<1||n>2)return error('#VALUE!');
        if(!args[0]||args[0].kind==='missing')return error('#VALUE!');
        const kind=scalar(evaluate(args[0],sheetId,owner,depth+1,environment));
        if(kind.kind==='pending'||kind.kind==='error')return kind;
        if(!args[1]||args[1].kind==='missing')return pivot?error('#REF!'):pending('unsupported-syntax','unsupported');
        let arg:FormulaNode=args[1],argSheet=sheetId;
        if(arg.kind==='name'){
          if(environment.has(formulaLocalName(arg.name)))return pending('unsupported-syntax','unsupported');
          const d=resolveDefinedName(document,arg.name,sheetId);if(!d)return error('#REF!');
          arg=parseFormula(d.source);argSheet=d.sheetId??'';
        }
        if(arg.kind!=='reference'&&arg.kind!=='range')return pending('unsupported-syntax','unsupported');
        const r=rectangle(arg,argSheet,owner);if(!r)return error('#REF!');
        const sheet=sheets.get(r.sheetId);if(!sheet)return error('#REF!');
        if(pivot){
          const pairs:[CalculatedValue,CalculatedValue][]=[];
          for(let i=2;i<n;i+=2){
            if(args[i]!.kind==='missing'||args[i+1]!.kind==='missing')return error('#VALUE!');
            const a=scalar(evaluate(args[i]!,sheetId,owner,depth+1,environment)),b=scalar(evaluate(args[i+1]!,sheetId,owner,depth+1,environment));
            if(a.kind==='pending'||a.kind==='error')return a;if(b.kind==='pending'||b.kind==='error')return b;
            pairs.push([a,b]);
          }
          const v=getPivotData(document,sheet,r,kind,pairs,tick);return v.kind==='unsupported'?pending('unsupported-syntax','unsupported'):v;
        }
        if(kind.kind!=='string')return error('#VALUE!');
        const type=kind.value.toLowerCase(),row=r.row1,col=r.column1;
        if(type==='row')return num(row);if(type==='col')return num(col);
        if(type==='address'){
          if(r.sheetId!==sheetId)return pending('unsupported-syntax','unsupported');
          let c=col,label='';while(c>0){tick();c--;label=String.fromCharCode(65+c%26)+label;c=Math.floor(c/26);}
          return {kind:'string',value:'$'+label+'$'+row};
        }
        if(type==='type'){
          const source=sheet.cells[row+':'+col]?.value;
          if(!source||source.kind==='blank'){
            const actual=getCell(r.sheetId,row,col,depth+1);
            if(actual.kind==='pending')return actual;
            return {kind:'string',value:actual.kind==='blank'?'b':'v'};
          }
          return {kind:'string',value:source.kind==='string'?'l':'v'};
        }
        if(type==='contents'){const v=getCell(r.sheetId,row,col,depth+1);return v.kind==='blank'?num(0):v;}
        if(['filename','format','color','parentheses','prefix','protect','width'].includes(type))return pending('unsupported-syntax','unsupported');
        return error('#VALUE!');
      }
      if(name==='PHONETIC'){
        if(node.args.length!==1||node.args[0]!.kind==='missing')return error('#VALUE!');
        let arg:FormulaNode=node.args[0]!,argSheet=sheetId;
        if(arg.kind==='name'&&!environment.has(formulaLocalName(arg.name))){
          const d=resolveDefinedName(document,arg.name,sheetId);if(!d)return error('#N/A');
          arg=parseFormula(d.source);argSheet=d.sheetId??'';
        }
        let r:Rectangle|undefined,value:EvaluationValue;
        if(arg.kind==='reference'||arg.kind==='range'){
          r=rectangle(arg,argSheet,owner);if(!r)return error('#REF!');
          value=getCell(r.sheetId,r.row1,r.column1,depth+1);
        }else{
          value=evaluate(arg,argSheet,owner,depth+1,environment);
          if(value.kind==='range-value'){r=value.range;value=getCell(r.sheetId,r.row1,r.column1,depth+1);}
        }
        if(value.kind==='pending'||value.kind==='error')return value;
        if(value.kind==='blank')return {kind:'string',value:''};
        if(value.kind!=='string')return pending('unsupported-syntax','unsupported');
        const source=r?sheets.get(r.sheetId)?.cells[r.row1+':'+r.column1]?.value:undefined;
        if(source?.kind!=='string'||!source.phonetic)return {kind:'string',value:value.value};
        let at=0,out='';
        for(const run of source.phonetic.runs){tick();out+=source.value.slice(at,run.start)+run.text;at=run.end;}
        out+=source.value.slice(at);
        return out.length<=32767?{kind:'string',value:out}:error('#VALUE!');
      }
      if(name==='FORMULATEXT'){
        if(node.args.length!==1||node.args[0]!.kind==='missing')return error('#VALUE!');
        let arg:FormulaNode=node.args[0]!,argSheet=sheetId;
        if(arg.kind==='name'){
          if(environment.has(formulaLocalName(arg.name)))return pending('unsupported-syntax','unsupported');
          const d=resolveDefinedName(document,arg.name,sheetId);if(!d)return error('#N/A');
          arg=parseFormula(d.source);argSheet=d.sheetId??'';
        }
        if(arg.kind!=='reference'&&arg.kind!=='range')return error('#VALUE!');
        const r=rectangle(arg,argSheet,owner);if(!r)return error('#N/A');
        const sheet=sheets.get(r.sheetId);if(!sheet)return error('#N/A');
        const key=r.row1+':'+r.column1,cell=sheet.cells[key];
        if(!cell||cell.value.kind!=='formula'||cell.value.source.length>8192||hiddenFormulaSets.get(sheet.id)?.has(key))return error('#N/A');
        return {kind:'string',value:cell.value.source};
      }
      if(name==='SUBTOTAL'||name==='AGGREGATE'||name==='LOOKUP'||name==='TEXTSPLIT'||name==='DOLLAR'){
        const args=node.args,n=args.length;
        const missing=(i:number)=>i>=n||args[i]!.kind==='missing';
        const value=(i:number)=>scalar(evaluate(args[i]!,sheetId,owner,depth+1,environment));
        const number=(i:number,fallback:number):number|ErrorValue|PendingValue=>{
          if(missing(i))return fallback;const v=value(i);return v.kind==='pending'?v:numeric(v);
        };
        const flag=(i:number,fallback:boolean):boolean|ErrorValue|PendingValue=>{
          if(missing(i))return fallback;const v=value(i);return v.kind==='pending'?v:logical(v);
        };
        const grid=(i:number)=>materialize(evaluate(args[i]!,sheetId,owner,depth+1,environment),depth);
        const finishUtility=(r:ReturnType<typeof aggregateValues>):EvaluationValue=>r.kind==='unsupported'?pending('unsupported-syntax','unsupported'):r;
        if(name==='DOLLAR'){
          if(n<1||n>2||missing(0))return error('#VALUE!');
          const d=number(1,2);if(typeof d!=='number')return d;
          const v=evaluate(args[0]!,sheetId,owner,depth+1,environment);
          return lift([v],depth,items=>{const a=numeric(items[0]!);return typeof a==='number'?finishUtility(dollarText(a,d)) as CalculatedValue|PendingValue:a;});
        }
        if(name==='LOOKUP'){
          if(n<2||n>3||missing(0)||missing(1))return error('#VALUE!');
          const k=grid(1);if('kind'in k)return k;
          const result=missing(2)?undefined:grid(2);if(result&&'kind'in result)return result;
          const v=evaluate(args[0]!,sheetId,owner,depth+1,environment);
          return lift([v],depth,items=>finishUtility(lookupUtility(items[0]!,k,result,tick)) as CalculatedValue|PendingValue);
        }
        if(name==='TEXTSPLIT'){
          if(n<2||n>6||missing(0)||missing(1)&&missing(2))return error('#VALUE!');
          const source=value(0);if(source.kind==='pending'||source.kind==='error')return source;
          const columns=missing(1)?undefined:grid(1);if(columns&&'kind'in columns)return columns;
          const rows=missing(2)?undefined:grid(2);if(rows&&'kind'in rows)return rows;
          const ignore=flag(3,false),mode=number(4,0);
          if(typeof ignore!=='boolean')return ignore;if(typeof mode!=='number')return mode;if(mode!==0&&mode!==1)return error('#VALUE!');
          const pad=missing(5)?error('#N/A'):value(5);if(pad.kind==='pending')return pad;
          const result=splitText(source,columns,rows,ignore,mode===1,pad,tick,maxArrayCells);
          return 'kind'in result?result.kind==='unsupported'?pending('unsupported-syntax','unsupported'):result:asArrayValue(result);
        }
        const subtotal=name==='SUBTOTAL',first=subtotal?1:2;
        if(n<first+1||n>255||missing(0))return error('#VALUE!');
        const f=number(0,0);if(typeof f!=='number')return f;
        const raw=Math.trunc(f),code=subtotal&&raw>=101?raw-100:raw;
        if(code<1||code>(subtotal?11:19)||subtotal&&raw!==code&&raw!==code+100)return error('#VALUE!');
        const o=subtotal?0:number(1,0);if(typeof o!=='number')return o;
        const option=Math.trunc(o);if(option<0||option>7)return error('#VALUE!');
        const ignoreHidden=subtotal?raw>=101:[1,3,5,7].includes(option),ignoreErrors=!subtotal&&[2,3,6,7].includes(option),ignoreNested=subtotal||option<4;
        if(!subtotal&&code>=14&&(n!==4||missing(3)))return error('#VALUE!');
        const k=!subtotal&&code>=14?number(3,0):undefined;
        if(k!==undefined&&typeof k!=='number')return k;
        const output:CalculatedValue[]=[];
        const append=(v:CalculatedValue)=>{assert(output.length<maxArrayCells,'limit','Aggregate collection budget exceeded');output.push(v);};
        const filteredRows=new Map<string,Map<number,boolean>>();
        for(let i=first;i<(code>=14?3:n);i++){
          if(missing(i))return error('#VALUE!');
          let arg=args[i]!,argSheet=sheetId;
          if(arg.kind==='name'&&!environment.has(formulaLocalName(arg.name))){
            const d=resolveDefinedName(document,arg.name,sheetId);if(!d)return pending('unsupported-syntax','unsupported');
            arg=parseFormula(d.source);argSheet=d.sheetId??'';
          }
          if(arg.kind!=='reference'&&arg.kind!=='range'){
            if(subtotal)return pending('unsupported-syntax','unsupported');
            const evaluated=evaluate(args[i]!,sheetId,owner,depth+1,environment);
            if(evaluated.kind==='range-value')return pending('unsupported-syntax','unsupported');
            const g=materialize(evaluated,depth);if('kind'in g)return g;
            if(g.values.length===1&&g.values[0]!.kind==='string')return pending('unsupported-syntax','unsupported');
            for(const item of g.values){tick();append(item);}continue;
          }
          const r=rectangle(arg,argSheet,owner);if(!r)return error('#REF!');
          const sheet=sheets.get(r.sheetId)!;
          const filter=sheet.autoFilter;
          const filterMemo=filteredRows.get(r.sheetId)??new Map<number,boolean>();filteredRows.set(r.sheetId,filterMemo);
          for(const entry of rangeEntries(r)){
            tick();if(ignoreHidden&&sheet.rows?.[String(entry.row)]?.hidden)continue;
            // Native filters apply to complete rows; formula filter keys
            // need the reference-Excel visibility model and stay guarded.
            if(filter?.criteria.length&&entry.row>filter.range.row&&entry.row<filter.range.row+filter.range.rowCount){
              let visible=filterMemo.get(entry.row);
              if(visible===undefined){
                visible=true;
                for(const criterion of filter.criteria){
                  tick();const source=sheet.cells[entry.row+':'+criterion.column]?.value;
                  if(source?.kind==='formula')return pending('unsupported-syntax','unsupported');
                  if(!matchesRowCriterion(source,criterion))visible=false;
                }
                filterMemo.set(entry.row,visible);
              }
              if(!visible)continue;
            }
            if(ignoreNested){
              const ast=parsed.get(calculationKey(r.sheetId,entry.row,entry.column))?.ast;
              let nested=false;
              if(ast)walkFormula(ast,n=>{tick();if(n.kind==='call'&&(canonicalFunctionName(n.name)==='SUBTOTAL'||!subtotal&&canonicalFunctionName(n.name)==='AGGREGATE'))nested=true;});
              if(nested)continue;
            }
            const item=getCell(r.sheetId,entry.row,entry.column,depth+1);
            if(item.kind==='pending')return item;append(item);
          }
        }
        return finishUtility(aggregateValues(code,output,ignoreErrors,k,tick));
      }
      const matrixSpec=M52_ARRAY_BY_NAME.get(name);
      if(matrixSpec){
        if(node.args.length<matrixSpec.min||node.args.length>matrixSpec.max)return error('#VALUE!');
        const inputs:(CalculationArray|undefined)[]=[];
        for(const [i,arg]of node.args.entries()){
          if(arg.kind==='missing'){if(i<matrixSpec.min)return error('#VALUE!');inputs.push(undefined);continue;}
          const value=evaluate(arg,sheetId,owner,depth+1,environment);if(value.kind==='pending'||value.kind==='error')return value;
          const grid=materialize(value,depth);if('kind'in grid)return grid;inputs.push(grid);
        }
        const result=evaluateM52Array(name,inputs,tick,maxArrayCells);
        return 'kind'in result?result.kind==='unsupported'?pending('unsupported-syntax','unsupported'):result:asArrayValue(result);
      }
      const extension=M37_BY_NAME.get(name)??M47_BY_NAME.get(name)??M48_BY_NAME.get(name)??M50_BY_NAME.get(name)??M52_BY_NAME.get(name)??M52_FINANCE_BY_NAME.get(name);
      if(extension)return extension.mode==='context'?evaluateReferenceFunction(name,node.args,sheetId,owner,depth,environment):evaluateM37(extension,node.args,sheetId,owner,depth,environment);
      if (node.args.length === 0 || node.args.length > 255) return error("#VALUE!");
      if(name==='LET'){
        if(node.args.length<3||node.args.length>253||node.args.length%2!==1)return error('#VALUE!');
        let scope=new Map(environment);
        for(let i=0;i<node.args.length-1;i+=2){
          const declaration=node.args[i]!;
          if(declaration.kind!=='name'||!isFormulaLocalName(declaration.name))return error('#VALUE!');
          const bindingScope=scope,bindingNode=node.args[i+1]!;
          scope=new Map(scope);
          const omitted=bindingNode.kind==='name'&&bindingScope.get(formulaLocalName(bindingNode.name))?.omitted===true;
          scope.set(formulaLocalName(declaration.name),{read:()=>evaluate(bindingNode,sheetId,owner,depth+1,bindingScope),...omitted?{omitted:true as const}:{}});
        }
        return evaluate(node.args[node.args.length-1]!,sheetId,owner,depth+1,scope);
      }
      if(name==='LAMBDA'){
        if(node.args.length>254)return error('#VALUE!');
        const parameters:string[]=[],seen=new Set<string>();
        for(const parameter of node.args.slice(0,-1)){
          if(parameter.kind!=='name'||!isFormulaLocalName(parameter.name,true))return error('#VALUE!');
          const name=formulaLocalName(parameter.name);if(seen.has(name))return error('#VALUE!');seen.add(name);parameters.push(name);
        }
        return {kind:'lambda-value',sheetId,parameters,body:node.args[node.args.length-1]!,environment:new Map(environment)};
      }
      if(!noLift&&liftedFunctions.has(name)){
        const two=['ROUND','MOD','ROUNDUP','ROUNDDOWN','POWER','EXACT','REPT','DAYS','EDATE','EOMONTH'];
        const three=['MID','DATE','TIME'];
        const optionalTwo=['TRUNC','LEFT','RIGHT','WEEKDAY'];
        const optionalThree=['FIND','SEARCH'];
        const n=node.args.length;
        if(name==='IFS'?n<2||n%2!==0:name==='SWITCH'?n<3:name==='SUBSTITUTE'?n<3||n>4:name==='REPLACE'?n!==4:two.includes(name)?n!==2:three.includes(name)?n!==3:optionalTwo.includes(name)?n<1||n>2:optionalThree.includes(name)?n<2||n>3:n!==1)return error('#VALUE!');
        const original=node,originalEnvironment=environment,values:EvaluationValue[]=[];
        for(const arg of original.args){const value=evaluate(arg,sheetId,owner,depth+1,originalEnvironment);if(value.kind==='pending')return value;values.push(value);}
        const bind=(values:readonly EvaluationValue[]):{call:Extract<FormulaNode,{kind:'call'}>;scope:Environment}=>{
          const scope=new Map(originalEnvironment),args=values.map((value,i):FormulaNode=>{
            if(original.args[i]?.kind==='missing')return {kind:'missing'};
            const name=`_EX_ARGUMENT_${i}`;scope.set(name,{value});return {kind:'name',name};
          });return {call:{...original,args},scope};
        };
        if(values.some(value=>value.kind==='array-value'||value.kind==='range-value'))return lift(values,depth,values=>{
          const bound=bind(values);return scalar(evaluate(bound.call,sheetId,owner,depth+1,bound.scope,true));
        });
        const bound=bind(values);node=bound.call;environment=bound.scope;
      }
      if((HIGHER_ORDER_FUNCTIONS as readonly string[]).includes(name)){
        const n=node.args.length,evalArg=(i:number)=>evaluate(node.args[i]!,sheetId,owner,depth+1,environment);
        if(name==='MAP'?n<2:name==='BYROW'||name==='BYCOL'?n!==2:n!==3)return error('#VALUE!');
        const fn=evalArg(n-1);
        if(fn.kind==='pending'||fn.kind==='error')return fn;
        if(fn.kind!=='lambda-value')return error('#VALUE!');
        const arity=name==='MAP'?n-1:name==='BYROW'||name==='BYCOL'?1:2;
        if(fn.parameters.length!==arity)return error('#VALUE!');
        const invoke=(args:readonly EvaluationValue[])=>invokeLambdaValues(fn,args,sheetId,owner,depth+1);
        // Excel cannot place nested array results into one MAP/SCAN/BYROW/BYCOL/MAKEARRAY cell.
        const one=(value:EvaluationValue):CalculatedValue|PendingValue=>{
          if(value.kind==='pending')return value;
          if(value.kind==='lambda-value')return error('#CALC!');
          if(value.kind==='range-value'||value.kind==='array-value'){
            const grid=materialize(value,depth);
            if('kind'in grid)return grid;
            return grid.values.length===1?grid.values[0]!:error('#CALC!');
          }
          return value;
        };
        const make=(rows:number,columns:number,read:(r:number,c:number)=>EvaluationValue):EvaluationValue=>{
          checkArraySize(rows,columns,maxArrayCells);
          const values:CalculatedValue[]=[];
          for(let r=0;r<rows;r++)for(let c=0;c<columns;c++){tick();const item=one(read(r,c));if(item.kind==='pending')return item;values.push(item);}
          return asArrayValue({rows,columns,values});
        };
        if(name==='MAKEARRAY'){
          const a=scalar(evalArg(0)),b=scalar(evalArg(1));
          if(a.kind==='pending')return a;if(b.kind==='pending')return b;
          const rows=numeric(a),cols=numeric(b);
          if(typeof rows!=='number')return rows;if(typeof cols!=='number')return cols;
          if(rows<1||cols<1)return error('#VALUE!');
          if(!Number.isSafeInteger(rows)||!Number.isSafeInteger(cols))return pending('unsupported-syntax','unsupported');
          return make(rows,cols,(r,c)=>invoke([num(r+1),num(c+1)]));
        }
        if(name==='MAP'){
          const grids:CalculationArray[]=[];
          for(let i=0;i<n-1;i++){const a=materialize(evalArg(i),depth);if('kind'in a)return a;grids.push(a);}
          const first=grids[0]!;
          // Do not invent mismatched-shape broadcasting rules until measured against Excel.
          if(grids.some(g=>g.rows!==first.rows||g.columns!==first.columns))return pending('unsupported-syntax','unsupported');
          return make(first.rows,first.columns,(r,c)=>invoke(grids.map(g=>g.values[r*g.columns+c]!)));
        }
        const a=materialize(evalArg(name==='REDUCE'||name==='SCAN'?1:0),depth);
        if('kind'in a)return a;
        if(name==='BYROW'||name==='BYCOL'){
          const rows=name==='BYROW';
          return make(rows?a.rows:1,rows?1:a.columns,(r,c)=>{
            const slice=createArray(rows?1:a.rows,rows?a.columns:1,(i,j)=>a.values[(rows?r:i)*a.columns+(rows?j:c)]!,tick,maxArrayCells);
            return invoke([asArrayValue(slice)]);
          });
        }
        const omitted=node.args[0]!.kind==='missing';
        if(omitted&&name==='SCAN')return pending('unsupported-syntax','unsupported');
        let acc:EvaluationValue=omitted?a.values[0]!:evalArg(0);
        if(acc.kind==='pending')return acc;
        const values:CalculatedValue[]=[];
        for(let i=omitted?1:0;i<a.values.length;i++){
          tick();acc=invoke([acc,a.values[i]!]);if(acc.kind==='pending')return acc;
          if(name==='SCAN'){
            const result=one(acc);if(result.kind==='pending')return result;
            // Nested arrays do not define an unambiguous next scalar accumulator.
            if(acc.kind==='array-value'&&acc.array.values.length!==1||acc.kind==='lambda-value'||acc.kind==='range-value')return error('#CALC!');
            acc=result;values.push(result);
          }
        }
        if(name==='REDUCE')return acc;
        return asArrayValue({rows:a.rows,columns:a.columns,values});
      }
      if((ARRAY_SHAPE_FUNCTIONS as readonly string[]).includes(name)){
        const n=node.args.length;
        const evalArg=(i:number)=>evaluate(node.args[i]!,sheetId,owner,depth+1,environment);
        const missing=(i:number)=>i>=n||node.args[i]!.kind==='missing';
        const integer=(i:number,fallback:number):number|ErrorValue|PendingValue=>{
          if(missing(i))return fallback;
          const v=scalar(evalArg(i));if(v.kind==='pending')return v;
          const x=numeric(v);if(typeof x!=='number')return x;
          return Number.isSafeInteger(x)?x:pending('unsupported-syntax','unsupported');
        };
        const result=(r:CalculationArray|ErrorValue):EvaluationValue=>'kind'in r?r:asArrayValue(r);
        const arrayArg=(i:number):CalculationArray|PendingValue=>materialize(evalArg(i),depth);
        if(name==='HSTACK'||name==='VSTACK'){
          const arrays:CalculationArray[]=[];
          for(let i=0;i<n;i++){if(missing(i))return pending('unsupported-syntax','unsupported');const a=arrayArg(i);if('kind'in a)return a;arrays.push(a);}
          return asArrayValue(stackArrays(arrays,name==='VSTACK',tick,maxArrayCells));
        }
        if(missing(0)||n<2&&name!=='TOCOL'&&name!=='TOROW')return error('#VALUE!');
        const array=arrayArg(0);if('kind'in array)return array;
        if(name==='CHOOSECOLS'||name==='CHOOSEROWS'){
          const indices:number[]=[];
          for(let i=1;i<n;i++){
            if(missing(i))return error('#VALUE!');
            const a=arrayArg(i);if('kind'in a)return a;
            if(a.rows>1&&a.columns>1)return pending('unsupported-syntax','unsupported');
            for(const v of a.values){tick();const x=numeric(v);if(typeof x!=='number')return x;if(!Number.isSafeInteger(x))return pending('unsupported-syntax','unsupported');indices.push(x);}
          }
          return result(selectArray(array,indices,name==='CHOOSEROWS',tick,maxArrayCells));
        }
        if(name==='TAKE'||name==='DROP'){
          if(n>3||missing(1)&&missing(2))return error('#VALUE!');
          const rows=integer(1,0),cols=integer(2,0);
          if(typeof rows!=='number')return rows;if(typeof cols!=='number')return cols;
          // Explicit DROP zero differs from missing and remains guarded pending Excel oracle.
          if(name==='DROP'&&(!missing(1)&&rows===0||!missing(2)&&cols===0))return pending('unsupported-syntax','unsupported');
          return result(sliceArray(array,missing(1)?undefined:rows,missing(2)?undefined:cols,name==='DROP',tick,maxArrayCells));
        }
        if(name==='TOCOL'||name==='TOROW'){
          if(n>3)return error('#VALUE!');
          const ignore=integer(1,0);if(typeof ignore!=='number')return ignore;
          const flag=missing(2)?bool(false):scalar(evalArg(2));if(flag.kind==='pending')return flag;
          const byColumn=logical(flag);if(typeof byColumn!=='boolean')return byColumn;
          return result(flattenArray(array,name==='TOCOL',ignore,byColumn,tick,maxArrayCells));
        }
        if(name==='EXPAND'){
          if(n>4)return error('#VALUE!');
          const rows=integer(1,array.rows),cols=integer(2,array.columns);
          if(typeof rows!=='number')return rows;if(typeof cols!=='number')return cols;
          const pad=missing(3)?error('#N/A'):scalar(evalArg(3));if(pad.kind==='pending')return pad;
          return result(expandArray(array,rows,cols,pad,tick,maxArrayCells));
        }
        if(n>3||missing(1))return error('#VALUE!');
        const count=integer(1,0);if(typeof count!=='number')return count;
        const pad=missing(2)?error('#N/A'):scalar(evalArg(2));if(pad.kind==='pending')return pad;
        return result(wrapArray(array,name==='WRAPCOLS',count,pad,tick,maxArrayCells));
      }
      if((ARRAY_FUNCTIONS as readonly string[]).includes(name)){
        const n=node.args.length;
        const evalArg=(i:number)=>evaluate(node.args[i]!,sheetId,owner,depth+1,environment);
        const scalarNumber=(i:number,fallback:number):number|ErrorValue|PendingValue=>{
          if(i>=n||node.args[i]!.kind==='missing')return fallback;
          const value=scalar(evalArg(i));return value.kind==='pending'?value:numeric(value);
        };
        const scalarFlag=(i:number):boolean|ErrorValue|PendingValue=>{
          if(i>=n||node.args[i]!.kind==='missing')return false;
          const value=scalar(evalArg(i));return value.kind==='pending'?value:logical(value);
        };
        if(name==='SEQUENCE'){
          if(n>4||node.args.every(arg=>arg.kind==='missing'))return error('#VALUE!');
          const args:number[]=[];for(let i=0;i<4;i++){const value=scalarNumber(i,1);if(typeof value!=='number')return value;args.push(value);}
          // Published Excel captures show near-integer dimension snapping;
          // the complete threshold is not specified by the function help.
          // Do not infer an arbitrary rounding rule from one observation.
          if(!Number.isInteger(args[0])||!Number.isInteger(args[1]))return pending('unsupported-syntax','unsupported');
          const result=sequenceArray(args[0]!,args[1]!,args[2]!,args[3]!,tick,maxArrayCells);return 'kind'in result?result:asArrayValue(result);
        }
        if(name==='TRANSPOSE'&&n!==1||name==='FILTER'&&(n<2||n>3)||name==='SORT'&&n>4||name==='UNIQUE'&&n>3||name==='SORTBY'&&n<2)return error('#VALUE!');
        const input=evalArg(0);if(input.kind==='error'||input.kind==='pending')return input;
        const array=materialize(input,depth);if('kind'in array)return array;
        if(name==='TRANSPOSE')return asArrayValue(transposeArray(array,tick,maxArrayCells));
        if(name==='FILTER'){
          const include=materialize(evalArg(1),depth);if('kind'in include)return include;
          const result=filterArray(array,include,logical,tick,maxArrayCells);
          if('kind'in result)return result.kind==='empty'?n===3?evalArg(2):error('#CALC!'):result;
          return asArrayValue(result);
        }
        if(name==='UNIQUE'){
          const byColumns=scalarFlag(1),once=scalarFlag(2);if(typeof byColumns!=='boolean')return byColumns;if(typeof once!=='boolean')return once;
          const result=uniqueArray(array,byColumns,once,tick,maxArrayCells);return 'kind'in result?result:asArrayValue(result);
        }
        if(name==='SORT'){
          const index=scalarNumber(1,1),order=scalarNumber(2,1),byColumns=scalarFlag(3);
          if(typeof index!=='number')return index;if(typeof order!=='number')return order;if(typeof byColumns!=='boolean')return byColumns;
          const result=sortArray(array,index,order,byColumns,tick,maxArrayCells);return 'kind'in result?result.kind==='unsupported'?pending('unsupported-syntax','unsupported'):result:asArrayValue(result);
        }
        const keys:{array:CalculationArray;order:number}[]=[];
        for(let i=1;i<n;i+=2){const key=materialize(evalArg(i),depth);if('kind'in key)return key;const order=scalarNumber(i+1,1);if(typeof order!=='number')return order;keys.push({array:key,order});}
        const result=sortByArray(array,keys,tick,maxArrayCells);return 'kind'in result?result.kind==='unsupported'?pending('unsupported-syntax','unsupported'):result:asArrayValue(result);
      }
      if(dateFunctions.has(name)){
        const args:CalculatedValue[]=[];
        for(const arg of node.args){
          const value=scalar(evaluate(arg,sheetId,owner,depth+1,environment));
          if(value.kind==='pending')return value;
          args.push(value);
        }
        const result=evaluateDateFunction(name,args,document.dateSystem??'1900');
        return !result||result.kind==='unsupported'?pending('unsupported-syntax','unsupported'):result;
      }
      if (name === "IF") {
        if (node.args.length < 2 || node.args.length > 3) return error("#VALUE!");
        const condition = evaluate(node.args[0], sheetId, owner, depth + 1,environment);
        if (condition.kind === "pending") return condition;
        if(condition.kind==='array-value'||condition.kind==='range-value'){
          const grid=materialize(condition,depth);if('kind'in grid)return grid;
          let needTrue=false,needFalse=false;
          const flags=grid.values.map(value=>{tick();const flag=logical(value);if(flag===true)needTrue=true;else if(flag===false)needFalse=true;return flag;});
          const yes=needTrue?evaluate(node.args[1]!,sheetId,owner,depth+1,environment):blank;
          const no=needFalse?(node.args[2]?evaluate(node.args[2],sheetId,owner,depth+1,environment):bool(false)):blank;
          if(yes.kind==='pending')return yes;if(no.kind==='pending')return no;
          const left=materialize(yes,depth),right=materialize(no,depth);if('kind'in left)return left;if('kind'in right)return right;
          const flagGrid:CalculationArray={rows:grid.rows,columns:grid.columns,values:flags.map(flag=>typeof flag==='boolean'?bool(flag):flag)};
          const rows=Math.max(grid.rows,left.rows,right.rows),columns=Math.max(grid.columns,left.columns,right.columns);
          return asArrayValue(createArray(rows,columns,(r,c)=>{
            const flag=arrayAt(flagGrid,r,c);return flag.kind==='error'?flag:arrayAt(flag.kind==='boolean'&&flag.value?left:right,r,c);
          },tick,maxArrayCells));
        }
        const plain=scalar(condition);if(plain.kind==='pending')return plain;
        const logicalValue = logical(plain);
        if (typeof logicalValue !== "boolean") return logicalValue;
        const chosen = logicalValue ? node.args[1] : node.args[2];
        return chosen ? evaluate(chosen, sheetId, owner, depth + 1,environment) : bool(false);
      }
      // Conditional error handling must not turn unsupported/stale source
      // formulas into valid values. Only an actual calculated error is caught.
      if(name==='IFERROR'||name==='IFNA'){
        if(node.args.length!==2)return error('#VALUE!');
        const value=evaluate(node.args[0],sheetId,owner,depth+1,environment);
        if(value.kind==='pending')return value;
        if(value.kind==='array-value'||value.kind==='range-value'){
          const grid=materialize(value,depth);if('kind'in grid)return grid;
          const catches=(item:CalculatedValue)=>item.kind==='error'&&(name==='IFERROR'||item.value==='#N/A');
          let needed=false;for(const item of grid.values){tick();if(catches(item))needed=true;}
          const fallback=needed?materialize(evaluate(node.args[1]!,sheetId,owner,depth+1,environment),depth):{rows:1,columns:1,values:[blank]};
          if('kind'in fallback)return fallback;
          const rows=Math.max(grid.rows,fallback.rows),columns=Math.max(grid.columns,fallback.columns);
          return asArrayValue(createArray(rows,columns,(r,c)=>{
            const item=arrayAt(grid,r,c),selected=catches(item)?arrayAt(fallback,r,c):item;
            return selected.kind==='blank'?{kind:'string',value:''}:selected;
          },tick,maxArrayCells));
        }
        const plain=scalar(value);if(plain.kind==='pending')return plain;
        const selected=plain.kind==='error'&&(name==='IFERROR'||plain.value==='#N/A')?evaluate(node.args[1],sheetId,owner,depth+1,environment):plain;
        return selected.kind==='blank'?{kind:'string',value:''}:selected;
      }
      if(['ISNUMBER','ISTEXT','ISLOGICAL','ISBLANK','ISERROR','ISERR','ISNA','ISNONTEXT'].includes(name)){
        if(node.args.length!==1)return error('#VALUE!');
        const value=scalar(evaluate(node.args[0],sheetId,owner,depth+1,environment));
        if(value.kind==='pending')return value;
        return bool(name==='ISNUMBER'?value.kind==='number':name==='ISTEXT'?value.kind==='string':name==='ISNONTEXT'?value.kind!=='string':name==='ISLOGICAL'?value.kind==='boolean':name==='ISBLANK'?value.kind==='blank':name==='ISERROR'?value.kind==='error':name==='ISNA'?value.kind==='error'&&value.value==='#N/A':value.kind==='error'&&value.value!=='#N/A');
      }
      const argValue=(index:number)=>scalar(evaluate(node.args[index]!,sheetId,owner,depth+1,environment));
      const rangeArg=(index:number):Rectangle|ErrorValue|PendingValue=>{
        const arg=node.args[index];
        if(arg?.kind==='error')return error(arg.value);
        if(arg?.kind==='spill'){
          const target=resolve(arg.reference,sheetId);if(!target)return error('#REF!');
          const value=evaluate(arg,sheetId,owner,depth+1,environment);if(value.kind==='pending'||value.kind==='error')return value;
          if(value.kind==='array-value')return {sheetId:target,row1:arg.reference.row,column1:arg.reference.column,row2:arg.reference.row+value.array.rows-1,column2:arg.reference.column+value.array.columns-1,owner};
        }
        if(arg?.kind==='name'){
          const definition=!environment.has(formulaLocalName(arg.name))?resolveDefinedName(document,arg.name,sheetId):undefined;
          if(definition){const ast=parseFormula(definition.source);if(ast.kind==='reference'||ast.kind==='range')return rectangle(ast,definition.sheetId??'',owner)??error('#REF!');}
          const value=evaluate(arg,sheetId,owner,depth+1,environment);
          if(value.kind==='range-value')return value.range;
          if(value.kind==='pending'||value.kind==='error')return value;
        }
        if(arg?.kind!=='reference'&&arg?.kind!=='range')return pending('unsupported-syntax','unsupported');
        return rectangle(arg,sheetId,owner)??error('#REF!');
      };
      if(['N','T','TYPE','ERROR.TYPE','ISEVEN','ISODD'].includes(name)){
        if(node.args.length!==1)return error('#VALUE!');
        if(name==='TYPE'){
          const value=evaluate(node.args[0]!,sheetId,owner,depth+1,environment);if(value.kind==='pending')return value;
          if(value.kind==='array-value'||value.kind==='range-value')return num(64);
          if(value.kind==='lambda-value')return pending('unsupported-syntax','unsupported');
          return num(value.kind==='string'?2:value.kind==='boolean'?4:value.kind==='error'?16:1);
        }
        const value=argValue(0);if(value.kind==='pending')return value;
        if(name==='ERROR.TYPE'){
          if(value.kind!=='error')return error('#N/A');
          const index=['#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A'].indexOf(value.value);
          return index>=0?num(index+1):pending('unsupported-syntax','unsupported');
        }
        if(value.kind==='error')return value;
        if(name==='T')return value.kind==='string'?value:{kind:'string',value:''};
        if(name==='N')return value.kind==='number'?value:num(value.kind==='boolean'?Number(value.value):0);
        const n=numeric(value);if(typeof n!=='number')return n;
        return bool((Math.abs(Math.trunc(n))%2===0)===(name==='ISEVEN'));
      }
      if(name==='CHOOSE'){
        if(node.args.length<2)return error('#VALUE!');
        const input=evaluate(node.args[0]!,sheetId,owner,depth+1,environment);if(input.kind==='pending')return input;
        if(input.kind==='array-value'||input.kind==='range-value'){
          const indexes=materialize(input,depth);if('kind'in indexes)return indexes;
          const choices=new Map<number,CalculationArray>(),selected:CalculatedValue[]=[];
          let rows=indexes.rows,columns=indexes.columns;
          for(const value of indexes.values){
            tick();const number=numeric(value);
            if(typeof number!=='number'){selected.push(number);continue;}
            const i=Math.trunc(number);if(i<1||i>=node.args.length){selected.push(error('#VALUE!'));continue;}
            selected.push(num(i));
            if(!choices.has(i)){
              const grid=materialize(evaluate(node.args[i]!,sheetId,owner,depth+1,environment),depth);if('kind'in grid)return grid;
              choices.set(i,grid);rows=Math.max(rows,grid.rows);columns=Math.max(columns,grid.columns);
            }
          }
          const selection:CalculationArray={rows:indexes.rows,columns:indexes.columns,values:selected};
          return asArrayValue(createArray(rows,columns,(r,c)=>{
            const chosen=arrayAt(selection,r,c);return chosen.kind==='number'?arrayAt(choices.get(chosen.value)!,r,c):chosen;
          },tick,maxArrayCells));
        }
        const value=scalar(input);if(value.kind==='pending')return value;
        const n=numeric(value);if(typeof n!=='number')return n;
        const index=Math.trunc(n);
        if(index<1||index>=node.args.length)return error('#VALUE!');
        // CHOOSE can return a reference to a caller such as SUM. Only the
        // selected value is evaluated; dependency collection still sees
        // all source references so edits never leave a stale selection.
        return evaluate(node.args[index]!,sheetId,owner,depth+1,environment);
      }
      if(name==='IFS'||name==='SWITCH'){
        const n=node.args.length;
        if(name==='IFS'?n<2||n%2!==0:n<3)return error('#VALUE!');
        // Materialize the scalar arguments without assuming IF's lazy
        // branch contract. Unsupported operations stay uncomputed even
        // when their value would not be selected by a condition.
        const values:CalculatedValue[]=[];
        for(let i=0;i<n;i++){const v=argValue(i);if(v.kind==='pending')return v;values.push(v);}
        if(name==='IFS'){
          for(let i=0;i<n;i+=2){const v=logical(values[i]!);if(typeof v!=='boolean')return v;if(v)return values[i+1]!;}
          return error('#N/A');
        }
        const expression=values[0]!;if(expression.kind==='error')return expression;
        const hasDefault=n%2===0,end=hasDefault?n-1:n;
        for(let i=1;i<end;i+=2){const v=values[i]!;if(v.kind==='error')return v;if(comparison(expression,v)===0)return values[i+1]!;}
        return hasDefault?values[n-1]!:error('#N/A');
      }
      // Order statistics and variance retain bounded sparse traversal. Centered,
      // normalized moments avoid losing small offsets and intermediate squares.
      if(['MEDIAN','LARGE','SMALL','STDEV','STDEVP','VAR','VARP'].includes(name)){
        const ordered=['MEDIAN','LARGE','SMALL'].includes(name),ranked=name==='LARGE'||name==='SMALL',values:number[]=[];
        if(ranked&&node.args.length!==2)return error('#VALUE!');
        const moments=new StableMoments();let count=0;
        const add=(v:CalculatedValue|PendingValue,reference:boolean):ErrorValue|PendingValue|undefined=>{
          tick();if(v.kind==='pending'||v.kind==='error')return v;
          if(reference&&v.kind!=='number'||v.kind==='blank')return;
          const n=numeric(v);if(typeof n!=='number')return n;
          if(ordered){assert(values.length<1000000,'limit','Statistic value budget exceeded');values.push(n);}
          count++;if(!ordered)moments.add(n);
        };
        for(const arg of node.args.slice(0,ranked?1:undefined)){
          const v=evaluate(arg,sheetId,owner,depth+1,environment);
          if(v.kind==='range-value'){
            const r=v.range;
            for(const item of rangeEntries(r)){
              const fail=add(getCell(r.sheetId,item.row,item.column,depth+1),true);if(fail)return fail;
            }
          }else if(v.kind==='array-value'){
            for(const value of v.array.values){const fail=add(value,true);if(fail)return fail;}
          }else{const fail=add(scalar(v),arg.kind==='reference');if(fail)return fail;}
        }
        if(ordered){
          if(!count)return error('#NUM!');
          values.sort((a,b)=>{tick();return a-b;});
          if(name==='MEDIAN'){const i=Math.floor(count/2);return num(count%2?values[i]!:values[i-1]!/2+values[i]!/2);}
          const k=argValue(1);if(k.kind==='pending')return k;const n=numeric(k);if(typeof n!=='number')return n;
          const index=Math.trunc(n);if(index<1||index>count)return error('#NUM!');
          return num(values[name==='SMALL'?index-1:count-index]!);
        }
        const sample=name==='STDEV'||name==='VAR';if(count<(sample?2:1))return error('#DIV/0!');
        const denominator=count-(sample?1:0);
        return num(name.startsWith('STDEV')?moments.deviation(denominator):moments.variance(denominator));
      }
      if(name==='SUMPRODUCT'){
        if(node.args.some(arg=>arg.kind!=='reference'&&arg.kind!=='range')){
          const grids:CalculationArray[]=[];
          for(const arg of node.args){const grid=materialize(evaluate(arg,sheetId,owner,depth+1,environment),depth);if('kind'in grid)return grid;grids.push(grid);}
          const first=grids[0]!;if(grids.some(grid=>grid.rows!==first.rows||grid.columns!==first.columns))return error('#VALUE!');
          const sum=new StableSum();
          for(let i=0;i<first.values.length;i++){
            tick();let product=1;
            for(const grid of grids){tick();const value=grid.values[i]!;if(value.kind==='error')return value;product*=value.kind==='number'?value.value:0;}
            sum.add(product);
          }
          return num(sum.value);
        }
        const ranges:Rectangle[]=[];
        for(let i=0;i<node.args.length;i++){const r=rangeArg(i);if('kind'in r)return r;ranges.push(r);}
        const base=ranges[0]!;
        if(ranges.some(r=>!sameShape(r,base)))return error('#VALUE!');
        // Union instead of intersection: errors or unsupported formulas in
        // another operand must not be masked by an implicit zero.
        const width=columnCount(base),positions=new Set<number>();
        for(const r of ranges)for(const item of rangeEntries(r)){
          tick();positions.add((item.row-r.row1)*width+item.column-r.column1);
        }
        const sum=new StableSum();
        for(const position of positions){let product=1;
          for(const r of ranges){
            const v=getCell(r.sheetId,r.row1+Math.floor(position/width),r.column1+position%width,depth+1);
            if(v.kind==='pending'||v.kind==='error')return v;
            product*=v.kind==='number'?v.value:0;
          }
          sum.add(product);
        }
        return num(sum.value);
      }
      if(['EXACT','SUBSTITUTE','REPLACE','FIND','SEARCH','REPT'].includes(name)){
        const n=node.args.length;
        if(name==='EXACT'||name==='REPT'?n!==2:name==='REPLACE'?n!==4:name==='SUBSTITUTE'?n<3||n>4:n<2||n>3)return error('#VALUE!');
        const values:CalculatedValue[]=[];
        for(let i=0;i<n;i++){const v=argValue(i);if(v.kind==='pending'||v.kind==='error')return v;values.push(v);}
        const text=(i:number)=>textValue(values[i]!);
        const integer=(i:number,otherwise:number)=>{if(i>=values.length)return otherwise;const v=numeric(values[i]!);return typeof v==='number'?Math.trunc(v):v;};
        const out=(s:string):CalculatedValue=>s.length>32767?error('#VALUE!'):{kind:'string',value:s};
        if(name==='EXACT')return bool(text(0)===text(1));
        if(name==='REPT'){const k=integer(1,0),s=text(0);if(typeof k!=='number')return k;if(k<0||k>32767||s.length*k>32767)return error('#VALUE!');return out(s.repeat(k));}
        if(name==='SUBSTITUTE'){
          const s=text(0),old=text(1),replacement=text(2),k=integer(3,0);
          if(typeof k!=='number')return k;if(n===4&&k<1)return error('#VALUE!');if(!old)return out(s);
          let result='',at=0,seen=0;
          for(;;){tick();const i=s.indexOf(old,at);if(i<0){result+=s.slice(at);break;}
            result+=s.slice(at,i)+(n===3||++seen===k?replacement:old);at=i+old.length;
            if(result.length>32767)return error('#VALUE!');
          }
          return out(result);
        }
        if(name==='REPLACE'){
          const start=integer(1,1),count=integer(2,0);if(typeof start!=='number')return start;if(typeof count!=='number')return count;
          if(start<1||count<0)return error('#VALUE!');const chars=Array.from(text(0));return out(chars.slice(0,start-1).join('')+text(3)+chars.slice(start-1+count).join(''));
        }
        const start=integer(2,1);if(typeof start!=='number')return start;
        const needle=Array.from(text(0)),hay=Array.from(text(1));
        if(start<1||start>hay.length+Number(!needle.length))return error('#VALUE!');
        // SEARCH wildcards retain explicit tilde escapes; match a substring,
        // not a regex. Test only candidate starts within the evaluation budget.
        if(name==='SEARCH'&&/[*?~]/.test(text(0))){
          const matcher=wildcardMatcher(text(0),tick,true);
          for(let i=start-1;i<hay.length;i++){for(let j=i;j<hay.length;j++)tick();if(matcher(hay.slice(i).join('')))return num(i+1);}
          return error('#VALUE!');
        }
        for(let i=start-1;i<=hay.length-needle.length;i++){
          tick();let equal=true;
          for(let j=0;j<needle.length;j++){tick();const a=hay[i+j]!,b=needle[j]!;if((name==='FIND'?a:a.toUpperCase())!==(name==='FIND'?b:b.toUpperCase())){equal=false;break;}}
          if(equal)return num(i+1);
        }
        return error('#VALUE!');
      }
      if(['COUNTIF','COUNTIFS','SUMIF','SUMIFS','AVERAGEIF','AVERAGEIFS','MAXIFS','MINIFS'].includes(name)){
        const countOnly=name.startsWith('COUNT'),average=name.startsWith('AVERAGE'),extreme=name==='MAXIFS'||name==='MINIFS',multi=name.endsWith('IFS'),n=node.args.length;
        const firstPair=multi&&!countOnly?1:0;
        if(multi?(n<firstPair+2||(n-firstPair)%2!==0):countOnly?n!==2:n<2||n>3)return error('#VALUE!');
        const checks:{range:Rectangle;matches:Criterion}[]=[];
        for(let i=firstPair;i<(multi?n:2);i+=2){
          const range=rangeArg(i);if('kind' in range)return range;
          const value=argValue(i+1);if(value.kind==='pending')return value;
          const matches=compileCriterion(value,tick,name==='AVERAGEIFS'||extreme);if(typeof matches!=='function')return matches;
          checks.push({range,matches});
        }
        const base=checks[0]!.range;
        if(checks.some(c=>!sameShape(c.range,base)))return error('#VALUE!');
        let output=base;
        if(!countOnly&&(multi||n===3)){
          const range=rangeArg(multi?0:2);if('kind' in range)return range;
          // SUMIF/AVERAGEIF can implicitly extend a differently sized
          // output range in Excel. Until dependency tracking represents
          // that effective range, do not silently compute a partial sum.
          if(!sameShape(base,range))return multi?error('#VALUE!'):pending('unsupported-syntax','unsupported');
          output=range;
        }
        const width=columnCount(base),area=rowCount(base)*width,positions=new Set<number>();
        // Visit only explicitly stored cells in the union of relative
        // ranges. Missing cells share the same criterion result, so whole
        // columns and rows don't need dense iteration.
        for(const r of [...checks.map(c=>c.range),...(!countOnly?[output]:[])]){
          for(const item of rangeEntries(r)){
            tick();positions.add((item.row-r.row1)*width+item.column-r.column1);
          }
        }
        // Matched physical blanks in an extrema range need a separate
        // Office reference corpus. Protect that unresolved profile rather
        // than guess whether a blank contributes zero or is ignored.
        let matchedBlank=extreme&&area>positions.size&&checks.every(c=>c.matches(blank));
        let count=countOnly&&checks.every(c=>c.matches(blank))?area-positions.size:0;const sum=new StableSum();
        let maximum=-Infinity,minimum=Infinity;
        const getAt=(r:Rectangle,position:number)=>getCell(r.sheetId,r.row1+Math.floor(position/width),r.column1+position%width,depth+1);
        for(const position of [...positions].sort((a,b)=>a-b)){
          tick();let matched=true;
          for(const check of checks){
            const v=getAt(check.range,position);if(v.kind==='pending')return v;
            if(!check.matches(v)){matched=false;break;}
          }
          if(!matched)continue;
          if(countOnly){count++;continue;}
          const v=getAt(output,position);if(v.kind==='pending'||v.kind==='error')return v;
          if(v.kind==='number'){sum.add(v.value);count++;maximum=Math.max(maximum,v.value);minimum=Math.min(minimum,v.value);}
          else if(extreme&&v.kind==='blank')matchedBlank=true;
          else if(v.kind==='boolean'&&name==='SUMIFS'){sum.add(Number(v.value));count++;}
        }
        // If treating a matched blank as zero or ignoring it produces the
        // same answer, no unresolved blank coercion can change this result.
        // Preserve only the sign-sensitive profile pending direct fixtures.
        if(extreme&&matchedBlank&&count&&(name==='MAXIFS'?maximum<0:minimum>0))return pending('unsupported-syntax','unsupported');
        return countOnly?num(count):extreme?num(count?(name==='MAXIFS'?maximum:minimum):0):average?count?num(sum.mean(count)):error('#DIV/0!'):num(sum.value);
      }
      if(name==='XLOOKUP'||name==='XMATCH'){
        const lookup=name==='XLOOKUP',n=node.args.length;
        if(lookup?n<3||n>6:n<2||n>4)return error('#VALUE!');
        const target=node.args[0]!.kind==='missing'?{kind:'missing' as const}:evaluate(node.args[0]!,sheetId,owner,depth+1,environment);
        if(target.kind==='pending'||target.kind==='error')return target;
        const keys=gridView(evaluate(node.args[1]!,sheetId,owner,depth+1,environment),depth);if('kind'in keys)return keys;
        if(keys.rows>1&&keys.columns>1)return error('#VALUE!');
        const length=Math.max(keys.rows,keys.columns);
        const output=lookup?gridView(evaluate(node.args[2]!,sheetId,owner,depth+1,environment),depth):keys;
        if('kind'in output)return output;
        const across=keys.rows===1&&(keys.columns>1||output.columns===1&&output.rows>1);
        if(lookup&&(across?output.columns!==length:output.rows!==length))return error('#VALUE!');
        const option=(index:number,fallback:number):number|ErrorValue|PendingValue=>{
          if(index>=n||node.args[index]!.kind==='missing')return fallback;
          const value=argValue(index);if(value.kind==='pending')return value;
          const number=numeric(value);return typeof number==='number'&&!Number.isInteger(number)?error('#VALUE!'):number;
        };
        const mode=option(lookup?4:2,0),direction=option(lookup?5:3,1);
        if(typeof mode!=='number')return mode;if(typeof direction!=='number')return direction;
        let uncomputed:PendingValue|undefined;
        const vector:LookupVector={length,get(index){
          const value=keys.get(across?0:index,across?index:0);
          if(value.kind==='pending'){uncomputed=value;return {kind:'unsupported'};}
          return value;
        },...(keys.range?{indices:function*(direction:1|-1){
          const r=keys.range!,positions:number[]=[];
          for(const item of rangeEntries(r)){tick();positions.push(across?item.column-r.column1:item.row-r.row1);}
          if(direction<0)positions.reverse();
          yield* positions;
        }}:{})};
        const search=(value:CalculatedValue|{kind:'missing'}):EvaluationValue=>{
          const match=lookupMatch(value,vector,mode,direction,tick);
          if(match.kind==='unsupported')return uncomputed??pending('unsupported-syntax','unsupported');
          if(match.kind==='error')return match;
          if(match.kind==='not-found')return lookup&&n>=4&&node.args[3]!.kind!=='missing'?evaluate(node.args[3]!,sheetId,owner,depth+1,environment):error('#N/A');
          if(!lookup)return num(match.index+1);
          const rows=across?output.rows:1,columns=across?1:output.columns;
          if(rows===1&&columns===1)return output.get(across?0:match.index,across?match.index:0);
          checkArraySize(rows,columns,maxArrayCells);const values:CalculatedValue[]=[];
          for(let r=0;r<rows;r++)for(let c=0;c<columns;c++){
            tick();const value=output.get(across?r:match.index,across?match.index:c);if(value.kind==='pending')return value;values.push(value);
          }
          return asArrayValue({rows,columns,values});
        };
        if(target.kind==='array-value'||target.kind==='range-value'){
          // Multiple lookup values lift a single result column/row. A result
          // array per lookup would be a nested array and remains protected.
          if(lookup&&(across?output.rows>1:output.columns>1))return pending('unsupported-syntax','unsupported');
          const input=materialize(target,depth);if('kind'in input)return input;
          const values:CalculatedValue[]=[];
          for(const value of input.values){tick();const found=search(value);if(found.kind==='pending')return found;if(found.kind==='array-value'||found.kind==='range-value'||found.kind==='lambda-value')return pending('unsupported-syntax','unsupported');values.push(found);}
          return asArrayValue({rows:input.rows,columns:input.columns,values});
        }
        if(target.kind==='lambda-value')return error('#VALUE!');
        return search(target);
      }
      if(['VLOOKUP','HLOOKUP','MATCH','INDEX'].includes(name)){
        const n=node.args.length;
        if(name==='INDEX'){
          if(n===4)return pending('unsupported-syntax','unsupported');
          if(n<2||n>3)return error('#VALUE!');
          const input=evaluate(node.args[0]!,sheetId,owner,depth+1,environment);
          if(input.kind==='pending'||input.kind==='error')return input;
          const grid=gridView(input,depth);if('kind'in grid)return grid;
          const first=argValue(1);if(first.kind==='pending')return first;
          const row=numeric(first);if(typeof row!=='number')return row;
          let rr=Math.trunc(row),cc=1;
          if(n===3){const second=argValue(2);if(second.kind==='pending')return second;const col=numeric(second);if(typeof col!=='number')return col;cc=Math.trunc(col);}
          else if(grid.rows===1){cc=rr;rr=1;}
          else if(grid.columns>1)cc=0;
          if(rr<0||cc<0||rr>grid.rows||cc>grid.columns)return error('#REF!');
          if(rr&&cc)return grid.get(rr-1,cc-1);
          const rows=rr?1:grid.rows,columns=cc?1:grid.columns,values:CalculatedValue[]=[];
          checkArraySize(rows,columns,maxArrayCells);
          for(let r=0;r<rows;r++)for(let c=0;c<columns;c++){
            tick();const value=grid.get(rr?rr-1:r,cc?cc-1:c);if(value.kind==='pending')return value;values.push(value);
          }
          return asArrayValue({rows,columns,values});
        }
        const match=name==='MATCH',horizontal=name==='HLOOKUP';
        if(match?n<2||n>3:n<3||n>4)return error('#VALUE!');
        const target=argValue(0);if(target.kind==='pending'||target.kind==='error')return target;
        const r=rangeArg(1);if('kind'in r)return r;
        if(match&&rowCount(r)>1&&columnCount(r)>1)return error('#N/A');
        const across=horizontal||match&&rowCount(r)===1;
        let returnIndex=1,mode=1;
        if(!match){
          const v=argValue(2);if(v.kind==='pending')return v;const number=numeric(v);if(typeof number!=='number')return number;
          returnIndex=Math.trunc(number);
          if(returnIndex<1)return error('#VALUE!');
          if(returnIndex>(across?rowCount(r):columnCount(r)))return error('#REF!');
        }
        const modeIndex=match?2:3;
        if(n>modeIndex&&node.args[modeIndex]!.kind!=='missing'){
          const v=argValue(modeIndex);if(v.kind==='pending')return v;
          if(match){const number=numeric(v);if(typeof number!=='number')return number;mode=Math.trunc(number);if(![-1,0,1].includes(mode))return error('#N/A');}
          else{const flag=logical(v);if(typeof flag!=='boolean')return flag;mode=flag?1:0;}
        }
        const length=across?columnCount(r):rowCount(r),keyRange={...r,row2:across?r.row1:r.row2,column2:across?r.column2:r.column1};
        // For approximate lookup, validate a contiguous sorted numeric
        // vector. Mixed, blank or unsorted vectors are intentionally not
        // assigned speculative Excel-compatible caches.
        if(mode!==0&&target.kind!=='number')return pending('unsupported-syntax','unsupported');
        if(target.kind==='blank')return pending('unsupported-syntax','unsupported');
        const exact=target.kind==='string'?wildcardMatcher(target.value,tick):undefined;
        let best=-1,previous:number|undefined,seen=0;
        for(const entry of rangeEntries(keyRange)){
          tick();const position=across?entry.column-r.column1:entry.row-r.row1;
          const v=getCell(r.sheetId,entry.row,entry.column,depth+1);
          if(v.kind==='pending')return v;
          if(mode===0){
            if(v.kind==='error')return pending('unsupported-syntax','unsupported');
            if(v.kind!=='blank'&&v.kind===target.kind&&(v.kind==='string'?exact!(v.value):v.value===target.value)){best=position;break;}
          }else{
            if(position!==seen++||v.kind!=='number'||previous!==undefined&&(mode===1?v.value<previous:v.value>previous))return pending('unsupported-syntax','unsupported');
            previous=v.value;const t=(target as NumberValue).value;
            if(mode===1?v.value<=t:v.value>=t)best=position;
          }
        }
        if(mode!==0&&seen!==length)return pending('unsupported-syntax','unsupported');
        if(best<0)return error('#N/A');
        if(match)return num(best+1);
        const value=getCell(r.sheetId,r.row1+(across?returnIndex-1:best),r.column1+(across?best:returnIndex-1),depth+1);
        return value.kind==='blank'?num(0):value;
      }
      if(name==='COUNTBLANK'){
        if(node.args.length!==1||!['reference','range','spill','name'].includes(node.args[0]!.kind))return error('#VALUE!');
        const value=evaluate(node.args[0],sheetId,owner,depth+1,environment);
        if(value.kind==='pending')return value;
        if(value.kind==='array-value'){
          let count=0;for(const v of value.array.values){tick();if(v.kind==='blank'||v.kind==='string'&&v.value==='')count++;}return num(count);
        }
        if(value.kind!=='range-value'){
          const arg=node.args[0]!;
          if(arg.kind==='range'||arg.kind==='reference'&&!resolve(arg,sheetId))return error('#REF!');
          return num(value.kind==='blank'||value.kind==='string'&&value.value===''?1:0);
        }
        const r=value.range;
        let count=(r.row2-r.row1+1)*(r.column2-r.column1+1);
        // Count implicit empty cells arithmetically; even an entire worksheet
        // is sparse and never expanded into millions of blank allocations.
        for(const entry of rangeEntries(r)){
          tick();const v=getCell(r.sheetId,entry.row,entry.column,depth+1);
          if(v.kind==='pending')return v;
          if(v.kind!=='blank'&&!(v.kind==='string'&&v.value===''))count--;
        }
        return num(count);
      }
      if(['INT','MOD','ROUNDUP','ROUNDDOWN','TRUNC','SIGN','SQRT','POWER'].includes(name)){
        const two=['MOD','ROUNDUP','ROUNDDOWN','POWER'].includes(name);
        if(name==='TRUNC'?node.args.length<1||node.args.length>2:node.args.length!==(two?2:1))return error('#VALUE!');
        const first=scalar(evaluate(node.args[0],sheetId,owner,depth+1,environment));
        if(first.kind==='pending')return first;const a=numeric(first);if(typeof a!=='number')return a;
        if(name==='INT')return num(Math.floor(a));
        if(name==='SIGN')return num(Math.sign(a));
        if(name==='SQRT')return a<0?error('#NUM!'):num(Math.sqrt(a));
        let b=0;
        if(node.args.length===2){const second=scalar(evaluate(node.args[1],sheetId,owner,depth+1,environment));if(second.kind==='pending')return second;const n=numeric(second);if(typeof n!=='number')return n;b=n;}
        if(name==='MOD'){
          if(b===0)return error('#DIV/0!');
          // Remainder with the divisor's sign, without an overflowing
          // quotient for very different magnitudes.
          const r=a%b;return num(r!==0&&(r<0)!==(b<0)?r+b:r);
        }
        if(name==='POWER'){if(a===0&&b<0)return error('#DIV/0!');if(a===0&&b===0)return error('#NUM!');return num(a**b);}
        return decimalRound(a,b,name==='ROUNDUP'?'up':'down');
      }
      if(['LEN','LEFT','RIGHT','MID','UPPER','LOWER','TRIM','CONCATENATE'].includes(name)){
        const count=node.args.length;
        if(name==='CONCATENATE'?count<1:name==='MID'?count!==3:name==='LEFT'||name==='RIGHT'?count<1||count>2:count!==1)return error('#VALUE!');
        const values:CalculatedValue[]=[];
        for(const arg of node.args){const v=scalar(evaluate(arg,sheetId,owner,depth+1,environment));if(v.kind==='pending'||v.kind==='error')return v;values.push(v);}
        const out=(text:string):CalculatedValue=>text.length>32767?error('#VALUE!'):{kind:'string',value:text};
        const text=textValue(values[0]!);
        if(name==='UPPER')return out(text.toUpperCase());
        if(name==='LOWER')return out(text.toLowerCase());
        if(name==='TRIM')return out(text.replace(/^ +| +$/g,'').replace(/ +/g,' '));
        if(name==='CONCATENATE'){
          let joined='';for(const v of values){tick();joined+=textValue(v);if(joined.length>32767)return error('#VALUE!');}return out(joined);
        }
        // Unicode code-point boundaries avoid manufacturing invalid
        // surrogate halves. Exact legacy Excel compatibility modes vary.
        const chars=Array.from(text);
        if(name==='LEN')return num(chars.length);
        const readInt=(index:number,defaultValue=1)=>{const v=values[index];if(!v)return defaultValue;const n=numeric(v);return typeof n==='number'?Math.trunc(n):n;};
        const n=readInt(1);if(typeof n!=='number')return n;
        if(name==='MID'){const size=readInt(2,0);if(typeof size!=='number')return size;return n<1||size<0?error('#VALUE!'):out(chars.slice(n-1,n-1+size).join(''));}
        if(n<0)return error('#VALUE!');
        return out((name==='LEFT'?chars.slice(0,n):chars.slice(Math.max(0,chars.length-n))).join(''));
      }
      if (name === "ABS" || name === "ROUND" || name === "NOT") {
        if (node.args.length !== (name === "ROUND" ? 2 : 1)) return error("#VALUE!");
        const first = scalar(evaluate(node.args[0], sheetId, owner, depth + 1,environment));
        if (first.kind === "pending") return first;
        if (name === "NOT") {
          const value = logical(first);
          return typeof value === "boolean" ? bool(!value) : value;
        }
        const n = numeric(first);
        if (typeof n !== "number") return n;
        if (name === "ABS") return num(Math.abs(n));
        const second = scalar(evaluate(node.args[1], sheetId, owner, depth + 1,environment));
        if (second.kind === "pending") return second;
        const places = numeric(second);
        return typeof places === "number" ? decimalRound(n, places) : places;
      }
      let count = 0, product = 1, minimum = Infinity, maximumValue = -Infinity, logicalCount = 0, and = true, or = false, xor = false;
      const sum=new StableSum();
      const accept = (value: CalculatedValue | PendingValue, reference: boolean): ErrorValue | PendingValue | undefined => {
        tick();
        if (value.kind === "pending") return value;
        if (name === "COUNTA") {
          if (value.kind !== "blank") count++;
          return;
        }
        if (name === "COUNT") {
          if (value.kind === "number" || !reference && (value.kind === "boolean" || value.kind === "string" && typeof numeric(value) === "number")) count++;
          return;
        }
        if (value.kind === "error") return value;
        if (name === "AND" || name === "OR" || name === "XOR") {
          if (reference && (value.kind === "blank" || value.kind === "string")) return;
          const v = logical(value);
          if (typeof v !== "boolean") return v;
          logicalCount++;
          and = and && v;
          or = or || v;
          xor = xor !== v;
          return;
        }
        if (reference && value.kind !== "number") return;
        const n = numeric(value);
        if (typeof n !== "number") return n;
        count++;
        if(name==='SUM'||name==='AVERAGE')sum.add(n);
        if(name==='PRODUCT')product*=n;
        minimum = Math.min(minimum, n);
        maximumValue = Math.max(maximumValue, n);
        return;
      };
      for (const argument of node.args) {
        const result = evaluate(argument, sheetId, owner, depth + 1,environment);
        if (result.kind === "range-value") {
          const r = result.range;
          for (const entry of rangeEntries(r)) {
            const failure = accept(getCell(r.sheetId, entry.row, entry.column, depth + 1), true);
            if (failure) return failure;
          }
        } else if(result.kind==='array-value'){
          for(const value of result.array.values){const failure=accept(value,true);if(failure)return failure;}
        }else {
          const failure = accept(scalar(result), argument.kind === "reference");
          if (failure) return failure;
        }
      }
      if (name === "COUNT" || name === "COUNTA") return num(count);
      if (name === "AND" || name === "OR" || name === "XOR") return logicalCount ? bool(name === "AND" ? and : name === "OR" ? or : xor) : error("#VALUE!");
      if (name === "AVERAGE") return count ? num(sum.mean(count)) : error("#DIV/0!");
      if (name === "MIN") return num(count ? minimum : 0);
      if (name === "MAX") return num(count ? maximumValue : 0);
      if(name==='PRODUCT')return num(count?product:0);
      return num(sum.value);
    };
    const traceTarget=options.traceCell?calculationKey(options.traceCell.sheetId,options.traceCell.row,options.traceCell.column):undefined;
    let traceSteps:CalculationTraceStep[]=[],traceTruncated=false,traceChars=0;
    const evaluate:typeof evaluateNode=traceTarget?(node,sheetId,owner,depth,environment=emptyEnvironment,noLift=false)=>{
      const value=evaluateNode(node,sheetId,owner,depth,environment,noLift);
      if(owner!==traceTarget||noLift||node.kind==='name'&&/^_EX_ARGUMENT_/i.test(node.name))return value;
      if(traceSteps.length>=160||traceChars>=64000){traceTruncated=true;return value;}
      const source=serializeFormula(node).slice(0,8192);traceChars+=source.length;
      const step={source,depth};
      if(value.kind==='pending')traceSteps.push({...step,kind:value.state});
      else if(value.kind==='lambda-value')traceSteps.push({...step,kind:'lambda'});
      else if(value.kind==='range-value')traceSteps.push({...step,kind:'range',rows:rowCount(value.range),columns:columnCount(value.range)});
      else if(value.kind==='array-value')traceSteps.push({...step,kind:'array',rows:value.array.rows,columns:value.array.columns,value:value.array.values[0]});
      else traceSteps.push({...step,kind:'scalar',value:value.kind==='string'?{...value,value:value.value.slice(0,2048)}:value});
      return value;
    }:evaluateNode;
    const valueResult=(value:EvaluationValue,depth:number,dynamic=false):MutableResult=>{
      if(value.kind==='range-value'){
        if(value.dynamicReference&&rowCount(value.range)===1&&columnCount(value.range)===1)value=scalar(value);
        else{const grid=materialize(value,depth);value='kind'in grid?grid:asArrayValue(grid);}
      }
      if(value.kind==='array-value'){
        const array=freezeArray(value.array,tick),first=array.values[0]!;
        return {state:first.kind==='error'?'error':'valid',value:first,array,dynamicArray:true};
      }
      if(value.kind==='lambda-value')value=error('#CALC!');
      const flag=dynamic||value.kind==='error'&&['#SPILL!','#CALC!'].includes(value.value)?{dynamicArray:true as const}:{};
      return value.kind==='pending'?{state:value.state,reason:value.reason,...flag}:
        {state:value.kind==='error'?'error':'valid',value:Object.freeze(value.kind==='blank'?num(0):{...value}),...flag};
    };
    const candidates=new Map<string,CalculationCell>();
    let collisionBlocked=new Set<string>();
    const physicalBlock=(entry:FormulaEntry,array:CalculationArray):boolean=>{
      const endRow=entry.row+array.rows-1,endColumn=entry.column+array.columns-1;
      if(endRow>maxRows||endColumn>maxColumns)return true;
      const sheet=sheets.get(entry.sheetId)!;
      const overlaps=(r:CalculationRegion)=>r.row<=endRow&&r.column<=endColumn&&r.row+r.rowCount-1>=entry.row&&r.column+r.columnCount-1>=entry.column;
      for(const r of sheet.merges??[]){tick();if(overlaps(r))return true;}
      for(const table of sheet.tables??[]){tick();if(overlaps(table.range))return true;}
      for(const cell of indexes.get(entry.sheetId)!.range(entry.row,entry.column,endRow,endColumn,tick)){
        tick();if(cell.row===entry.row&&cell.column===entry.column)continue;
        if(sheet.cells[cell.key]!.value.kind!=='blank')return true;
      }
      return false;
    };
    const calculateCell = (key: string, depth = 0): CalculationCell => {
      const found = results.get(key);
      if (found) return found;
      if (active.has(key)) {
        for (let i = stack.indexOf(key); i < stack.length; i++) cycles.add(stack[i]);
        return { state: "error", value: error("#REF!"), reason: "cycle" };
      }
      assert(depth <= maxDepth, "limit", "Calculation dependency depth exceeded");
      const entry = formulaEntries.get(key);
      assert(entry, "invalid", "Missing formula entry");
      active.add(key);stack.push(key);if(!computedKeys.has(key)){computedKeys.add(key);computedCells++;}
      let result:MutableResult;
      try{
        const dynamic=!!entry.parsed.ast&&(formulaExplicitArrayResult(entry.parsed.ast)||namedLambdaCall(entry.parsed.ast,entry.sheetId));
        if(forcedCycles.has(key))result={state:'error',value:error('#REF!'),reason:'cycle',...(dynamic?{dynamicArray:true}: {})};
        else if(!entry.parsed.ast)result={state:'unsupported',reason:'unsupported-syntax'};
        else{
          hyperlinkTargets.delete(key);cubeTargets.delete(key);
          result=valueResult(evaluate(entry.parsed.ast,entry.sheetId,key,depth),depth,dynamic);
          const link=hyperlinkTargets.get(key);if(result.state==='valid'&&link)result.hyperlink=link;
          const cube=cubeTargets.get(key);if(result.state==='valid'&&cube)result.cube=cube;
          if(cycles.has(key))result={state:'error',value:error('#REF!'),reason:'cycle',...(dynamic?{dynamicArray:true}: {})};
          if(result.array){
            if(physicalBlock(entry,result.array))result={state:'error',value:error('#SPILL!'),dynamicArray:true};
            else {
              candidates.set(key,Object.freeze({...result}));
              if(collisionBlocked.has(key))result={state:'error',value:error('#SPILL!'),dynamicArray:true};
            }
          }
        }
        if(result.state==='unsupported'||result.state==='stale'){
          const importedCache=!options.cachedSources||options.cachedSources.get(key)===entry.parsed.source?options.cachedValues?.get(key):undefined;
          const retainedCache=this.#previous?.documentId===document.documentId&&this.#parsed.get(key)?.source===entry.parsed.source?this.#results.get(key)?.value:undefined;
          const cache=importedCache??retainedCache;
          if(cache!==undefined)result.value=cache;
        }
        if(result.value)result.value=Object.freeze({...result.value});
        results.set(key,Object.freeze(result));return result;
      }finally{stack.pop();active.delete(key);}
    };
    const calculatePreviewCell=(key:string,depth:number):CalculationCell=>{
      tick();const found=previewCache.get(key);if(found)return found;
      if(key===previewKey||previewActive.has(key)){previewCycle=true;return {state:'error',value:error('#REF!'),reason:'cycle'};}
      assert(depth<=maxDepth,'limit','Calculation preview dependency depth exceeded');
      const entry=formulaEntries.get(key);if(!entry?.parsed.ast)return {state:'unsupported',reason:'unsupported-syntax'};
      previewActive.add(key);
      try{
        previewCubeTargets.delete(key);
        let result=valueResult(evaluate(entry.parsed.ast,entry.sheetId,key,depth),depth,formulaExplicitArrayResult(entry.parsed.ast));
        const cube=previewCubeTargets.get(key);if(result.state==='valid'&&cube)result.cube=cube;
        if(result.array&&physicalBlock(entry,result.array))result={state:'error',value:error('#SPILL!'),dynamicArray:true};
        previewCache.set(key,Object.freeze(result));return result;
      }finally{previewActive.delete(key);}
    };
    const runPass=()=>{
      ordinals.clear();
      const counts=new Map<string,number>(),ready:string[]=[];
      for(const key of dirty){
        const count=[...deps.get(key)??[]].filter(d=>{tick();return dirty.has(d);}).length;
        counts.set(key,count);if(!count)ready.push(key);
      }
      for(let head=0;head<ready.length;head++){
        const key=ready[head]!;calculateCell(key);
        for(const next of reverse.get(key)??[]){
          if(!counts.has(next))continue;tick();const count=counts.get(next)!-1;counts.set(next,count);if(!count)ready.push(next);
        }
      }
      for(const key of dirty)if(!results.has(key))calculateCell(key);
    };
    const allocateSpills=():Map<string,CalculationCell>=>{
      const occupied=new Map<string,CalculationCell>(),blocked=new Set<string>();
      const ordered=[...candidates].sort(([a],[b])=>{
        tick();const aa=formulaEntries.get(a)!,bb=formulaEntries.get(b)!;return aa.sheetId.localeCompare(bb.sheetId)||aa.row-bb.row||aa.column-bb.column;
      });
      for(const [key,candidate] of ordered){
        const entry=formulaEntries.get(key)!,array=candidate.array!;
        let collision=false;
        for(let r=0;r<array.rows&&!collision;r++)for(let c=0;c<array.columns;c++){
          tick();if(occupied.has(calculationKey(entry.sheetId,entry.row+r,entry.column+c))){collision=true;break;}
        }
        if(collision){blocked.add(key);results.set(key,Object.freeze({state:'error',value:error('#SPILL!'),dynamicArray:true}));continue;}
        const anchor=Object.freeze({sheetId:entry.sheetId,row:entry.row,column:entry.column});
        for(let r=0;r<array.rows;r++)for(let c=0;c<array.columns;c++){
          tick();const spill:CalculationSpill=Object.freeze({anchor,rowOffset:r,columnOffset:c,rows:array.rows,columns:array.columns});
          const value=array.values[r*array.columns+c]!,cell=Object.freeze(r===0&&c===0?{...candidate,spill}:{state:value.kind==='error'?'error' as const:'valid' as const,value,spill});
          const address=calculationKey(entry.sheetId,entry.row+r,entry.column+c);results.set(address,cell);occupied.set(address,cell);
        }
      }
      collisionBlocked=blocked;return occupied;
    };
    const discoverSpillCycles=(occupied:ReadonlyMap<string,CalculationCell>):boolean=>{
      const graph=new Map<string,Set<string>>();
      derivedReverse.clear();
      for(const [reader,reads] of dynamicReads){
        const edges=new Set<string>();
        for(const address of reads){
          tick();if(formulaEntries.has(address))edges.add(address);
          else {const spill=occupied.get(address)?.spill;if(spill)edges.add(calculationKey(spill.anchor.sheetId,spill.anchor.row,spill.anchor.column));}
        }
        graph.set(reader,edges);
        for(const dependency of edges){tick();const dependents=derivedReverse.get(dependency)??new Set<string>();dependents.add(reader);derivedReverse.set(dependency,dependents);}
      }
      const colors=new Map<string,number>(),path:string[]=[],positions=new Map<string,number>();let changed=false;
      for(const key of graph.keys()){
        if(colors.has(key))continue;
        const frames:{key:string;children:string[];at:number}[]=[];
        const push=(key:string)=>{colors.set(key,1);positions.set(key,path.length);path.push(key);frames.push({key,children:[...graph.get(key)??[]],at:0});};
        push(key);
        while(frames.length){
          tick();const frame=frames[frames.length-1]!;
          if(frame.at===frame.children.length){frames.pop();colors.set(frame.key,2);positions.delete(frame.key);path.pop();continue;}
          const next=frame.children[frame.at++]!;
          if(colors.get(next)===1){for(let i=positions.get(next)!;i<path.length;i++){tick();if(!forcedCycles.has(path[i]!)){forcedCycles.add(path[i]!);changed=true;}}}
          else if(!colors.has(next))push(next);
        }
      }
      return changed;
    };
    const sameResults=(a:ReadonlyMap<string,CalculationCell>,b:ReadonlyMap<string,CalculationCell>):boolean=>{
      if(a.size!==b.size)return false;
      for(const [key,value] of a){
        tick();const next=b.get(key);
        if(!next||value.state!==next.state||value.reason!==next.reason||value.dynamicArray!==next.dynamicArray||!sameValue(value.value,next.value)||JSON.stringify(value.hyperlink??null)!==JSON.stringify(next.hyperlink??null)||JSON.stringify(value.cube??null)!==JSON.stringify(next.cube??null)||value.array?.rows!==next.array?.rows||value.array?.columns!==next.array?.columns)return false;
        const x=value.spill,y=next.spill;
        if(!!x!==!!y||x&&y&&(x.anchor.sheetId!==y.anchor.sheetId||x.anchor.row!==y.anchor.row||x.anchor.column!==y.anchor.column||x.rowOffset!==y.rowOffset||x.columnOffset!==y.columnOffset||x.rows!==y.rows||x.columns!==y.columns))return false;
      }
      return true;
    };
    if(dirty.size){
      let previousPass:ReadonlyMap<string,CalculationCell>|undefined;
      for(let pass=0;;pass++){
        assert(pass<=maxDepth,'limit','Dynamic array dependency stabilization budget exceeded');
        candidates.clear();cycles.clear();dynamicReads.clear();traceSteps=[];traceTruncated=false;traceChars=0;runPass();
        if(!dynamicWorkbook)break;
        const occupied=allocateSpills(),newCycles=discoverSpillCycles(occupied);
        if(previousPass&&!newCycles&&sameResults(previousPass,results)){spillView=occupied;break;}
        previousPass=new Map(results);spillView=occupied;results=new Map();
      }
    }
    options.cancellation?.throwIfCancelled();
    if(deadline!==undefined)assert(options.now!()<=deadline,'limit','Calculation deadline exceeded');
    const spills=new Map<string,CalculationArray>();
    for(const [key,result] of results)if(result.array)spills.set(key,result.array);
    const preview=(sheetId:string,source:string,position?:{readonly row:number;readonly column:number}):CalculationCell=>{
      if(!sheets.has(sheetId))return {state:'error',value:error('#REF!')};
      if(position)assertCellAddress(position.row,position.column);
      const oldSteps=steps,oldDeadline=deadline;
      steps=0;deadline=previewTimeBudget===undefined?undefined:options.now!()+previewTimeBudget;
      previewKey=position?calculationKey(sheetId,position.row,position.column):undefined;previewCycle=false;inPreview=true;previewOrdinals.clear();previewSamples.clear();
      try{
        if(position&&previewKey){
          if(namedWorkbook||dynamicReferenceWorkbook)for(const key of formulaEntries.keys()){tick();previewAffected.add(key);}
          const queue=[previewKey,...rangeIndex.query(sheetId,position.row,position.column,tick)];
          for(const key of queue)previewAffected.add(key);
          for(let at=0;at<queue.length;at++)for(const dependent of [...reverse.get(queue[at]!)??[],...derivedReverse.get(queue[at]!)??[]]){
            tick();if(!previewAffected.has(dependent)){previewAffected.add(dependent);queue.push(dependent);}
          }
        }
        tick();let ast:FormulaNode;
        try{ast=parseFormula(source,{cancellation:options.cancellation});}
        catch(failure){if(failure instanceof OfficeError&&['invalid','unsupported'].includes(failure.code))return Object.freeze({state:'unsupported',reason:'unsupported-syntax'});throw failure;}
        const result=valueResult(evaluate(ast,sheetId,'@preview',0),0,formulaExplicitArrayResult(ast));
        if(previewCycle)return Object.freeze({state:'error',value:error('#REF!'),reason:'cycle'});
        options.cancellation?.throwIfCancelled();if(deadline!==undefined)assert(options.now!()<=deadline,'limit','Calculation preview deadline exceeded');
        return Object.freeze(result);
      }finally{steps=oldSteps;deadline=oldDeadline;previewKey=undefined;previewCycle=false;inPreview=false;previewAffected.clear();previewCache.clear();previewActive.clear();previewCubeTargets.clear();dynamicReads.delete('@preview');}
    };
    this.#previous=document;this.#parsed=parsed;this.#results=new Map(results);this.#index=rangeIndex;
    this.#sheetIndexes=sheetIndexes;this.#dependencies=deps;this.#reverse=reverse;this.#limits=limits;
    return Object.freeze({cells:new Map(results),spills:new Map(spills),computedCells,steps,...(traceTarget?{trace:{steps:traceSteps.slice(),truncated:traceTruncated}}:{}),evaluate:preview,get(sheetId:string,row:number,column:number):CalculationCell{
      assertCellAddress(row,column);const key=calculationKey(sheetId,row,column);
      if(results.has(key))return results.get(key)!;
      if(!sheets.has(sheetId))return {state:'error',value:error('#REF!')};
      const value=sheets.get(sheetId)?.cells[`${row}:${column}`]?.value??blank;
      return value.kind==='formula'?{state:'stale'}:{state:value.kind==='error'?'error':'valid',value:value.kind==='string'&&value.phonetic?{kind:'string',value:value.value}:value};
    }});
  }
  clear() {
    this.#previous = void 0;
    this.#results.clear();
    this.#parsed.clear();
    this.#index = new RangeDependencyIndex([]);
    this.#sheetIndexes.clear();
    this.#dependencies.clear();
    this.#reverse.clear();
    this.#limits='';
  }
}
