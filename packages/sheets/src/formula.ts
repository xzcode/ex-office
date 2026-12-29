/**
 * SHT-03 / I18N-03: recovered from the 2026-11-25 M3 browser bundle.
 * Type declarations and invalid end-of-input handling are reconstructed.
 * This is a candidate parser, not the complete formula engine or original source.
 */
import { assert, assertCellAddress, OfficeError, type Cancellation } from '@office-ex/contracts';
import type { CellValue } from '@office-ex/core';
import {regionalNumberSymbols} from './regional.js';
import { DATE_FUNCTIONS } from './date-functions.js';
import {M52_LINKS_NAMES,M52_LINKS_FUTURE_NAMES,M52_LINKS_ARRAY_NAMES} from './m52-links-catalog.js';
import {M52_TEXT_PIVOT_NAMES} from './m52-text-pivot-catalog.js';
import {M52_ENGINEERING_NAMES,M52_ENGINEERING_FUTURE_NAMES,M52_ENGINEERING_ARRAY_NAMES} from './m52-engineering-catalog.js';
import {M52_UTILITY_NAMES,M52_UTILITY_FUTURE_NAMES,M52_UTILITY_ARRAY_NAMES} from './m52-utility-catalog.js';
import {M52_FINANCE_NAMES,M52_FINANCE_BY_NAME} from './m52-finance-catalog.js';
import {M52_ARRAY_NAMES,M52_ARRAY_FUTURE_NAMES,M52_ARRAY_RESULT_NAMES} from './m52-array-catalog.js';
import {M52_NAMES,M52_FUTURE_NAMES,M52_BY_NAME} from './m52-catalog.js';
import {M50_NAMES,M50_FUTURE_NAMES,M50_BY_NAME} from './m50-catalog.js';
import {M48_NAMES,M48_FUTURE_NAMES,M48_BY_NAME} from './m48-catalog.js';
import {M47_NAMES,M47_FUTURE_NAMES,M47_BY_NAME} from './m47-catalog.js';
import { M37_NAMES,M37_FUTURE_NAMES,M37_BY_NAME } from './m37-catalog.js';

export type FormulaError = Extract<CellValue, {kind:'error'}>['value'];
export type BinaryOperator = '=' | '<>' | '<' | '>' | '<=' | '>=' | '&' | '+' | '-' | '*' | '/' | '^';
export interface FormulaReference { kind: 'reference'; sheet?: string; row: number; column: number; rowAbsolute: boolean; columnAbsolute: boolean }
export interface FormulaRange { kind: 'range'; start: FormulaReference; end: FormulaReference; axis?: 'rows' | 'columns' }
export type FormulaNode =
  | FormulaReference | FormulaRange
  | { kind: 'name'; name: string }
  | { kind: 'array'; rows: FormulaNode[][] }
  | { kind: 'spill'; reference: FormulaReference }
  | { kind: 'invoke'; callee: FormulaNode; args: FormulaNode[] }
  | { kind: 'number'; value: number }
  | { kind: 'string'; value: string }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error'; value: FormulaError }
  | { kind: 'missing' }
  | { kind: 'unary'; operator: '+' | '-' | '%'; operand: FormulaNode }
  | { kind: 'binary'; operator: BinaryOperator; left: FormulaNode; right: FormulaNode }
  | { kind: 'call'; name: string; args: FormulaNode[]; explicitBuiltin?:true };
export interface ParseFormulaOptions { mode?: 'canonical' | 'regional'; locale?: string; maxTokens?: number; maxDepth?: number; cancellation?: Cancellation }
type TokenKind = 'number' | 'word' | 'quoted' | 'string' | 'symbol' | 'error' | 'end';
interface Token { kind: TokenKind; text: string }
interface Separators { readonly decimal: string; readonly argument: string }

export const ARRAY_SHAPE_FUNCTIONS = Object.freeze(['TAKE','DROP','HSTACK','VSTACK','CHOOSECOLS','CHOOSEROWS','EXPAND','TOCOL','TOROW','WRAPROWS','WRAPCOLS'] as const);
export const HIGHER_ORDER_FUNCTIONS = Object.freeze(['MAP','REDUCE','SCAN','BYROW','BYCOL','MAKEARRAY'] as const);
export const ARRAY_FUNCTIONS = Object.freeze(['FILTER','SORT','UNIQUE','SEQUENCE','TRANSPOSE','SORTBY', ...ARRAY_SHAPE_FUNCTIONS, ...HIGHER_ORDER_FUNCTIONS] as const);
export const SUPPORTED_FUNCTIONS = Object.freeze(["SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "IF", "AND", "OR", "NOT", "ROUND", "ABS", "IFERROR", "ISNUMBER", "ISTEXT", "ISLOGICAL", "ISBLANK", "ISERROR", "ISERR", "ISNA", "PRODUCT", "INT", "MOD", "ROUNDUP", "ROUNDDOWN", "TRUNC", "SIGN", "SQRT", "POWER", "LEN", "LEFT", "RIGHT", "MID", "UPPER", "LOWER", "TRIM", "CONCATENATE", "COUNTBLANK", "COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS", "AVERAGEIF", "AVERAGEIFS", "VLOOKUP", "HLOOKUP", "MATCH", "INDEX", "MEDIAN", "LARGE", "SMALL", "STDEV", "STDEVP", "VAR", "VARP", "SUMPRODUCT", "EXACT", "SUBSTITUTE", "REPLACE", "FIND", "SEARCH", "REPT", "IFNA", "IFS", "SWITCH", "XOR", "TRUE", "FALSE", "NA", "N", "T", "TYPE", "ERROR.TYPE", "ISNONTEXT", "ISEVEN", "ISODD", "CHOOSE", "XLOOKUP", "XMATCH", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "MAXIFS", "MINIFS", ...DATE_FUNCTIONS, ...ARRAY_FUNCTIONS, 'LET','LAMBDA', ...M37_NAMES,...M47_NAMES,...M48_NAMES,...M50_NAMES,...M52_NAMES,...M52_ARRAY_NAMES,...M52_FINANCE_NAMES,...M52_UTILITY_NAMES,...M52_ENGINEERING_NAMES,...M52_TEXT_PIVOT_NAMES,...M52_LINKS_NAMES,'INDIRECT','OFFSET','NOW','TODAY','RAND','RANDBETWEEN']);
var functions = new Set(SUPPORTED_FUNCTIONS);
/** These functions were added after the base SpreadsheetML function set.
 * Only known implemented names are normalized; unknown source formula names
 * and their extension prefixes must remain opaque for safe preservation. */
export const FUTURE_FUNCTIONS = Object.freeze(['IFNA','IFS','SWITCH','XOR','XLOOKUP','XMATCH','STDEV.S','STDEV.P','VAR.S','VAR.P','MAXIFS','MINIFS','DAYS','FILTER','SORT','UNIQUE','SEQUENCE','SORTBY','LET','LAMBDA', ...ARRAY_SHAPE_FUNCTIONS, ...HIGHER_ORDER_FUNCTIONS, ...M37_FUTURE_NAMES,...M47_FUTURE_NAMES,...M48_FUTURE_NAMES,...M50_FUTURE_NAMES,...M52_FUTURE_NAMES,...M52_ARRAY_FUTURE_NAMES,...M52_UTILITY_FUTURE_NAMES,...M52_ENGINEERING_FUTURE_NAMES,...M52_LINKS_FUTURE_NAMES] as const);
const futureFunctions = new Set<string>(FUTURE_FUNCTIONS);
export function canonicalFunctionName(name:string):string {
  const upper=name.toUpperCase();
  if(upper==='_XLFN._XLWS.FILTER')return 'FILTER';
  if(upper==='_XLFN._XLWS.SORT')return 'SORT';
  return upper.startsWith('_XLFN.')&&futureFunctions.has(upper.slice(6))?upper.slice(6):upper;
}
/** Internal OOXML lambda parameter prefixes are interpreted only in a
 * lexical environment. Unknown/global names are never rewritten in source. */
export function formulaLocalName(name:string):string {
  const upper=name.toUpperCase();
  return upper.startsWith('_XLPM.')?upper.slice(6):upper;
}
export function isFormulaLocalName(name:string,lambda=false):boolean {
  const plain=formulaLocalName(name);
  const cell=/^([A-Z]{1,3})([1-9]\d*)$/i.exec(plain);
  let isCell=false;
  if(cell){let column=0;for(const ch of cell[1]!.toUpperCase())column=column*26+ch.charCodeAt(0)-64;isCell=column<=16384&&Number(cell[2])<=1048576;}
  return plain.length>0&&plain.length<=255&&/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(plain)&&
    !/^(TRUE|FALSE|R|C)$/i.test(plain)&&!/^R\d*C\d*$/i.test(plain)&&!isCell&&(!lambda||!plain.includes('.'));
}
export function isSupportedFunction(name: string): boolean {
  return functions.has(canonicalFunctionName(name));
}
export const FORMULA_ALIASES: Readonly<Record<string, Readonly<Record<string, string>>>> = Object.freeze({
  de: Object.freeze({ SUMME: "SUM", MITTELWERT: "AVERAGE", ANZAHL: "COUNT", ANZAHL2: "COUNTA", WENN: "IF", UND: "AND", ODER: "OR", NICHT: "NOT", RUNDEN: "ROUND" }),
  fr: Object.freeze({ SOMME: "SUM", MOYENNE: "AVERAGE", NB: "COUNT", NBVAL: "COUNTA", SI: "IF", ET: "AND", OU: "OR", NON: "NOT", ARRONDI: "ROUND" }),
  es: Object.freeze({SUMA:"SUM",PROMEDIO:"AVERAGE",CONTAR:"COUNT",CONTARA:"COUNTA",SI:"IF",Y:"AND",O:"OR",NO:"NOT",REDONDEAR:"ROUND"}),
  it: Object.freeze({SOMMA:"SUM",MEDIA:"AVERAGE","CONTA.NUMERI":"COUNT","CONTA.VALORI":"COUNTA",SE:"IF",E:"AND",O:"OR",NON:"NOT",ARROTONDA:"ROUND"})
});
export function columnName(column: number): string {
  assertCellAddress(1, column);
  let text2 = "";
  for (let current = column; current; current = Math.floor((current - 1) / 26)) text2 = String.fromCharCode(65 + (current - 1) % 26) + text2;
  return text2;
}
export function columnNumber(name: string): number {
  assert(/^[A-Za-z]{1,3}$/.test(name), "invalid", "Invalid column label");
  let result = 0;
  for (const ch of name.toUpperCase()) result = result * 26 + ch.charCodeAt(0) - 64;
  assertCellAddress(1, result);
  return result;
}
const separatorsCache = new Map<string, Separators>();
export function formulaSeparators(locale: string): Separators {
  const found = separatorsCache.get(locale);
  if (found) return found;
  const decimal=regionalNumberSymbols(locale).decimal;
  const result = Object.freeze({ decimal, argument: decimal === "," ? ";" : "," });
  if (separatorsCache.size >= 128) { const oldest = separatorsCache.keys().next().value; if (oldest !== undefined) separatorsCache.delete(oldest); }
  separatorsCache.set(locale, result);
  return result;
}
var errorPattern = /^(?:#NULL!|#DIV\/0!|#VALUE!|#REF!|#NAME\?|#NUM!|#N\/A|#SPILL!|#CALC!)/i;
function lex(source: string, options: ParseFormulaOptions): Token[] {
  assert(source.startsWith("=") && source.length > 1 && source.length <= 8192, "invalid", "Invalid formula length or prefix");
  const separators = options.mode === "regional" ? formulaSeparators(options.locale ?? "en-US") : { decimal: ".", argument: "," };
  const regional=options.mode==='regional'?regionalNumberSymbols(options.locale??'en-US'):undefined;
  const digit=(ch:string)=>regional?.digits.get(ch)??ch;
  const isDigit=(ch:string)=>/^[0-9]$/.test(digit(ch));
  const symbolValue=(ch:string)=>regional&&(ch===regional.minus||ch==='−')?'-':regional&&ch===regional.plus?'+':regional&&ch===regional.percent?'%':ch;
  const tokens: Token[] = [];
  const max = options.maxTokens ?? 8192;
  assert(Number.isInteger(max) && max > 0 && max <= 32768, "invalid", "Invalid token budget");
  const push = (kind: TokenKind, text2: string) => {
    assert(tokens.length < max, "limit", "Formula token budget exceeded");
    tokens.push({ kind, text: text2 });
  };
  let inArray=false;
  for (let index = 1; index < source.length; ) {
    options.cancellation?.throwIfCancelled();
    const ch = source[index];
    if (/\s/u.test(ch)) {
      index++;
      continue;
    }
    if (ch === '"' || ch === "'") {
      const quote = ch;
      index++;
      let text2 = "";
      let closed = false;
      while (index < source.length) {
        const c = source[index++];
        if (c === quote) {
          if (source[index] === quote) {
            text2 += quote;
            index++;
          } else {
            closed = true;
            break;
          }
        } else text2 += c;
      }
      assert(closed, "invalid", "Unterminated formula literal");
      push(quote === '"' ? "string" : "quoted", text2);
      continue;
    }
    if (ch === "#") {
      const match = errorPattern.exec(source.slice(index));
      if(!match){push('symbol','#');index++;continue;}
      push("error", match[0].toUpperCase());
      index += match[0].length;
      continue;
    }
    if(ch==='{'){assert(!inArray,'invalid','Nested array constants are invalid');inArray=true;push('symbol','{');index++;continue;}
    if(ch==='}'){assert(inArray,'invalid','Unmatched array delimiter');inArray=false;push('symbol','}');index++;continue;}
    if(inArray&&(ch===';'||ch===(separators.decimal===','?'\\':','))){push('symbol',ch===';'?';':',');index++;continue;}
    if (isDigit(ch) || ch === separators.decimal && isDigit(source[index+1]??'')) {
      let number='', decimal=false;
      while(index<source.length&&(isDigit(source[index]!)||!decimal&&source[index]===separators.decimal)){
        if(source[index]===separators.decimal){decimal=true;number+='.';}
        else number+=digit(source[index]!);
        index++;
      }
      if(/^[Ee]$/.test(source[index]??'')){
        let end=index+1;
        const sign=symbolValue(source[end]??'');
        if(sign==='+'||sign==='-')end++;
        if(isDigit(source[end]??'')){
          number+='E'+(end>index+1?sign:'');
          while(isDigit(source[end]??'')){number+=digit(source[end]!);end++;}
          index=end;
        }
      }
      assert(Number.isFinite(Number(number)), "invalid", "Non-finite formula literal");
      push("number",number);
      continue;
    }
    if (/[\p{L}_$\\]/u.test(ch)) {
      const start = index++;
      while (index < source.length && /[\p{L}\p{N}_.$\\]/u.test(source[index])) index++;
      push("word", source.slice(start, index));
      continue;
    }
    const pair = source.slice(index, index + 2);
    if (["<>", "<=", ">="].includes(pair)) {
      push("symbol", pair);
      index += 2;
      continue;
    }
    if (ch === separators.argument) {
      push("symbol", ",");
      index++;
      continue;
    }
    const op=symbolValue(ch);
    assert("+-*/^&=<>%():!".includes(op), "unsupported", "Unsupported formula syntax");
    push("symbol", op);
    index++;
  }
  tokens.push({ kind: "end", text: "" });
  return tokens;
}
const precedence: Record<string, number> = { "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5 };
export function parseFormula(source: string, options: ParseFormulaOptions = {}): FormulaNode {
  const tokens = lex(source, options);
  let cursor = 0;
  const maxDepth = options.maxDepth ?? 128;
  assert(Number.isInteger(maxDepth) && maxDepth >= 1 && maxDepth <= 256, "invalid", "Invalid formula depth budget");
  const peek = (): Token => tokens[cursor] ?? { kind: "end", text: "" };
  const take = (): Token => { const token = peek(); assert(token.kind !== "end", "invalid", "Unexpected end of formula"); cursor++; return token; };
  const symbol = (text: string): boolean => peek().kind === "symbol" && peek().text === text;
  const expect = (text2: string) => {
    const token = take();
    assert(token.kind === "symbol" && token.text === text2, "invalid", "Unexpected formula token");
  };
  const reference = (token: Token, sheet?: string): FormulaReference | undefined => {
    if (token.kind !== "word") return undefined;
    const match = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)$/.exec(token.text);
    if (!match) return void 0;
    const row = Number(match[4]);let column=0;
    for(const ch of match[2]!.toUpperCase())column=column*26+ch.charCodeAt(0)-64;
    // An identifier outside the worksheet's A1 address space can be a
    // lexical name. Explicit $ references still receive address validation.
    if((row>1048576||column>16384)&&!match[1]&&!match[3])return undefined;
    assertCellAddress(row, column);
    return { kind: "reference", ...sheet !== void 0 ? { sheet } : {}, row, column, rowAbsolute: !!match[3], columnAbsolute: !!match[1] };
  };
  const parseReference = (first: Token, sheet?: string): FormulaReference | FormulaRange | undefined => {
    if (first.kind !== "word" && first.kind !== "number") return undefined;
    const start = reference(first, sheet);
    if (start) {
      if (!symbol(":")) return start;
      take();
      let endToken2 = take();
      let endSheet = sheet;
      if (symbol("!")) {
        assert(endToken2.kind === "word" || endToken2.kind === "quoted", "invalid", "Invalid range sheet");
        endSheet = endToken2.text;
        take();
        endToken2 = take();
      }
      const end = reference(endToken2, endSheet);
      assert(end, "unsupported", "Unsupported range endpoint");
      assert((end.sheet ?? sheet) === sheet, "unsupported", "Three-dimensional range is unsupported");
      return { kind: "range", start, end };
    }
    if (!symbol(":")) return void 0;
    const col = /^(\$?)([A-Za-z]{1,3})$/.exec(first.text), row = /^(\$?)([1-9]\d*)$/.exec(first.text);
    assert(col || row, "unsupported", "Unsupported reference range");
    take();
    const endToken = take();
    assert(endToken.kind === "word" || endToken.kind === "number", "invalid", "Invalid range endpoint token");
    if (col) {
      const other2 = /^(\$?)([A-Za-z]{1,3})$/.exec(endToken.text);
      assert(other2, "invalid", "Invalid whole column range");
      return { kind: "range", axis: "columns", start: { kind: "reference", ...sheet !== void 0 ? { sheet } : {}, row: 1, column: columnNumber(col[2]), rowAbsolute: false, columnAbsolute: !!col[1] }, end: { kind: "reference", ...sheet !== void 0 ? { sheet } : {}, row: 1048576, column: columnNumber(other2[2]), rowAbsolute: false, columnAbsolute: !!other2[1] } };
    }
    const other = /^(\$?)([1-9]\d*)$/.exec(endToken.text);
    assert(other, "invalid", "Invalid whole row range");
    assert(row, "invalid", "Invalid whole row range");
    const firstRow = Number(row[2]), lastRow = Number(other[2]);
    assertCellAddress(firstRow, 1);
    assertCellAddress(lastRow, 1);
    return { kind: "range", axis: "rows", start: { kind: "reference", ...sheet !== void 0 ? { sheet } : {}, row: firstRow, column: 1, rowAbsolute: !!row[1], columnAbsolute: false }, end: { kind: "reference", ...sheet !== void 0 ? { sheet } : {}, row: lastRow, column: 16384, rowAbsolute: !!other[1], columnAbsolute: false } };
  };
  const argumentsList=(depth:number):FormulaNode[]=>{
    expect('(');
    const args:FormulaNode[]=[];
    if(!symbol(')'))while(true){
      assert(args.length<255,'limit','Function argument budget exceeded');
      args.push(symbol(',')||symbol(')')?{kind:'missing'}:expression(1,depth+1));
      if(!symbol(','))break;
      take();
    }
    expect(')');return args;
  };
  const atom = (depth: number): FormulaNode => {
    assert(depth <= maxDepth, "limit", "Formula AST depth exceeded");
    options.cancellation?.throwIfCancelled();
    const token = take();
    if (token.kind === "symbol" && (token.text === "+" || token.text === "-")) return { kind: "unary", operator: token.text, operand: primary(depth + 1) };
    if (token.kind === "symbol" && token.text === "(") {
      const value = expression(1, depth + 1);
      expect(")");
      return value;
    }
    if(token.kind==='symbol'&&token.text==='{'){
      const rows:FormulaNode[][]=[[]];
      while(true){
        let item=take(),sign=1;
        if(item.kind==='symbol'&&(item.text==='+'||item.text==='-')){sign=item.text==='-'?-1:1;item=take();assert(item.kind==='number','invalid','Only numbers may be signed in array constants');}
        let value:FormulaNode;
        if(item.kind==='number')value={kind:'number',value:sign*Number(item.text)};
        else if(item.kind==='string')value={kind:'string',value:item.text};
        else if(item.kind==='error')value={kind:'error',value:item.text as FormulaError};
        else if(item.kind==='word'&&/^(TRUE|FALSE)$/i.test(item.text))value={kind:'boolean',value:item.text.toUpperCase()==='TRUE'};
        else throw new OfficeError('invalid','Array constants require literal values');
        rows[rows.length-1]!.push(value);
        if(symbol('}')){take();break;}
        if(symbol(';')){take();rows.push([]);}
        else expect(',');
      }
      assert(rows.every(row=>row.length===rows[0]!.length),'invalid','Array constant must be rectangular');
      return {kind:'array',rows};
    }
    if (token.kind === "string") return { kind: "string", value: token.text };
    if (token.kind === "error") return { kind: "error", value: token.text as FormulaError };
    if ((token.kind === "word" || token.kind === "quoted") && symbol("!")) {
      take();
      const ref2 = parseReference(take(), token.text);
      assert(ref2, "unsupported", "Only cell and range sheet references are supported");
      return ref2;
    }
    if (token.kind === "word" && symbol("(")) {
      const args=argumentsList(depth);
      const upper = token.text.toUpperCase();
      const name = options.mode === "regional" ? FORMULA_ALIASES[(options.locale ?? "en-US").split("-")[0]]?.[upper] ?? upper : upper;
      const canonical=canonicalFunctionName(name);
      return { kind: "call", name:canonical, args, ...(canonical!==name&&name.startsWith('_XLFN.')?{explicitBuiltin:true as const}:{}) };
    }
    const ref = parseReference(token);
    if (ref) return ref;
    if (token.kind === "number") return { kind: "number", value: Number(token.text) };
    if (token.kind === "word" && /^(TRUE|FALSE)$/i.test(token.text)) return { kind: "boolean", value: token.text.toUpperCase() === "TRUE" };
    if(token.kind==='word')return {kind:'name',name:token.text};
    throw new OfficeError("unsupported", "Unsupported named reference or formula token");
  };
  const primary=(depth:number):FormulaNode=>{
    let left=atom(depth);
    while(symbol('%')||symbol('#')||symbol('(')){
      if(symbol('('))left={kind:'invoke',callee:left,args:argumentsList(depth)};
      else if(take().text==='%')left={kind:'unary',operator:'%',operand:left};
      else {assert(left.kind==='reference','unsupported','A spill operator requires a cell anchor');left={kind:'spill',reference:left};}
    }
    return left;
  };
  const expression = (minimum: number, depth: number): FormulaNode => {
    assert(depth <= maxDepth, "limit", "Formula AST depth exceeded");
    let left = primary(depth);
    while (peek().kind === "symbol" && (precedence[peek().text] ?? 0) >= minimum) {
      const operator = take().text as BinaryOperator;
      const right = expression(precedence[operator] + 1, depth + 1);
      left = { kind: "binary", operator, left, right };
    }
    return left;
  };
  const ast = expression(1, 1);
  assert(peek().kind === "end", "unsupported", "Unsupported trailing formula syntax");
  walkFormula(ast, () => {
  }, maxDepth);
  return ast;
}
export function walkFormula(ast: FormulaNode, visit: (node: FormulaNode) => void, maxDepth = 128): void {
  const stack = [{ node: ast, depth: 1 }];
  let count = 0;
  while (stack.length) {
    const { node, depth } = stack.pop()!;
    assert(depth <= maxDepth && ++count <= 8192, "limit", "Formula AST budget exceeded");
    visit(node);
    if (node.kind === "binary") stack.push({ node: node.right, depth: depth + 1 }, { node: node.left, depth: depth + 1 });
    else if (node.kind === "unary") stack.push({ node: node.operand, depth: depth + 1 });
    else if (node.kind === "call") for (let i = node.args.length - 1; i >= 0; i--) stack.push({ node: node.args[i], depth: depth + 1 });
    else if(node.kind==='spill')stack.push({node:node.reference,depth:depth+1});
    else if(node.kind==='invoke'){
      for(let i=node.args.length-1;i>=0;i--)stack.push({node:node.args[i]!,depth:depth+1});
      stack.push({node:node.callee,depth:depth+1});
    }else if(node.kind==='array')for(let r=node.rows.length-1;r>=0;r--)for(let c=node.rows[r]!.length-1;c>=0;c--)stack.push({node:node.rows[r]![c]!,depth:depth+1});
  }
}
export function formulaIsSupported(ast: FormulaNode,externalNames:ReadonlySet<string>=new Set()): boolean {
  walkFormula(ast,()=>{});
  const check=(n:FormulaNode,names:ReadonlySet<string>):boolean=>{
    if(n.kind==='name')return names.has(formulaLocalName(n.name));
    if(n.kind==='unary')return check(n.operand,names);
    if(n.kind==='binary')return check(n.left,names)&&check(n.right,names);
    if(n.kind==='invoke')return check(n.callee,names)&&n.args.every(a=>check(a,names));
    if(n.kind==='array')return n.rows.every(row=>row.every(a=>['number','string','boolean','error'].includes(a.kind)));
    if(n.kind!=='call')return true;
    const functionName=canonicalFunctionName(n.name);
    if(!n.explicitBuiltin&&names.has(formulaLocalName(n.name)))return n.args.every(a=>check(a,names));
    if(!isSupportedFunction(functionName))return false;
    if(functionName==='LET'){
      if(n.args.length<3||n.args.length%2!==1)return true;
      const scope=new Set(names);
      for(let i=0;i<n.args.length-1;i+=2){
        const name=n.args[i]!;
        if(name.kind!=='name'||!isFormulaLocalName(name.name)||!check(n.args[i+1]!,scope))return false;
        scope.add(formulaLocalName(name.name));
      }
      return check(n.args[n.args.length-1]!,scope);
    }
    if(functionName==='LAMBDA'){
      if(!n.args.length)return true;
      const scope=new Set(names);
      for(const name of n.args.slice(0,-1)){
        if(name.kind!=='name'||!isFormulaLocalName(name.name,true))return false;
        scope.add(formulaLocalName(name.name));
      }
      return check(n.args[n.args.length-1]!,scope);
    }
    return n.args.every(a=>check(a,names));
  };
  return check(ast,externalNames);
}
/** Conservative result-shape marker, also retained on a blocked/empty
 * dynamic formula. A successful runtime array is always marked separately. */
export function formulaMayReturnArray(ast:FormulaNode):boolean {
  if(['array','range','spill','invoke','name'].includes(ast.kind))return true;
  if(ast.kind==='unary')return formulaMayReturnArray(ast.operand);
  if(ast.kind==='binary')return formulaMayReturnArray(ast.left)||formulaMayReturnArray(ast.right);
  if(ast.kind!=='call')return false;
  const name=canonicalFunctionName(ast.name);
  if(M52_LINKS_ARRAY_NAMES.has(name)||M52_ENGINEERING_ARRAY_NAMES.has(name)||M52_UTILITY_ARRAY_NAMES.has(name)||M52_ARRAY_RESULT_NAMES.has(name)||(ARRAY_FUNCTIONS as readonly string[]).includes(name)||['XLOOKUP','LET','LAMBDA','INDIRECT','OFFSET'].includes(name))return true;
  if(['ROW','COLUMN','ISFORMULA'].includes(name))return ast.args.some(formulaMayReturnArray);
  if(['IF','IFERROR','IFNA','IFS','SWITCH','CHOOSE','INDEX'].includes(name))return ast.args.some(formulaMayReturnArray);
  const aggregators=['RTD','CUBEMEMBER','CUBEMEMBERPROPERTY','CUBESET','CUBESETCOUNT','CUBERANKEDMEMBER','CUBEVALUE','CUBEKPIMEMBER','HYPERLINK','INFO','ISOMITTED','CELL','GETPIVOTDATA','FORMULATEXT','PHONETIC','SUBTOTAL','AGGREGATE','SUM','AVERAGE','MIN','MAX','COUNT','COUNTA','AND','OR','XOR','PRODUCT','COUNTBLANK','COUNTIF','COUNTIFS','SUMIF','SUMIFS','AVERAGEIF','AVERAGEIFS','MAXIFS','MINIFS','MEDIAN','STDEV','STDEVP','VAR','VARP','STDEV.S','STDEV.P','VAR.S','VAR.P','SUMPRODUCT','TYPE'];
  return !aggregators.includes(name)&&(M37_BY_NAME.get(name)??M47_BY_NAME.get(name)??M48_BY_NAME.get(name)??M50_BY_NAME.get(name)??M52_BY_NAME.get(name)??M52_FINANCE_BY_NAME.get(name))?.mode!=='range'&&ast.args.some(formulaMayReturnArray);
}
/** Static shape analysis is deliberately broad for invalidation. It must not
 * turn ordinary scalar lookup/aggregation formulas into native array formulas.
 * Actual runtime arrays and modern array errors are flagged by the calculator. */
export function formulaExplicitArrayResult(ast:FormulaNode):boolean {
  if(ast.kind==='array'||ast.kind==='range'||ast.kind==='spill'||ast.kind==='invoke')return true;
  if(ast.kind!=='call')return false;
  const name=canonicalFunctionName(ast.name);
  return M52_LINKS_ARRAY_NAMES.has(name)||M52_ENGINEERING_ARRAY_NAMES.has(name)||M52_UTILITY_ARRAY_NAMES.has(name)||M52_ARRAY_RESULT_NAMES.has(name)||(ARRAY_FUNCTIONS as readonly string[]).includes(name)||name==='LET'||name==='LAMBDA';
}
export function isDynamicFormulaSource(source:string):boolean {
  try{return formulaMayReturnArray(parseFormula(source));}
  catch(failure){if(failure instanceof OfficeError&&['invalid','unsupported'].includes(failure.code))return false;throw failure;}
}
function refText(ref: FormulaReference, includeSheet = true): string {
  return `${includeSheet && ref.sheet !== void 0 ? `'${ref.sheet.replaceAll("'", "''")}'!` : ""}${ref.columnAbsolute ? "$" : ""}${columnName(ref.column)}${ref.rowAbsolute ? "$" : ""}${ref.row}`;
}
export function serializeFormula(ast: FormulaNode): string {
  const boundNames=new Set<string>();
  walkFormula(ast, (node) => {
    if(node.kind==='call'&&canonicalFunctionName(node.name)==='LET')for(let i=0;i<node.args.length-1;i+=2){const name=node.args[i]!;if(name.kind==='name')boundNames.add(formulaLocalName(name.name));}
    if(node.kind==='call'&&canonicalFunctionName(node.name)==='LAMBDA')for(const name of node.args.slice(0,-1))if(name.kind==='name')boundNames.add(formulaLocalName(name.name));
  });
  const part = (node: FormulaNode): string => {
    switch (node.kind) {
      case "number":
        assert(Number.isFinite(node.value), "invalid", "Invalid formula number");
        return String(node.value);
      case "string":
        return `"${node.value.replaceAll('"', '""')}"`;
      case "boolean":
        return node.value ? "TRUE" : "FALSE";
      case "error":
        return node.value;
      case "missing":
        return "";
      case 'name':return node.name;
      case 'array':return `{${node.rows.map(row=>row.map(part).join(',')).join(';')}}`;
      case 'spill':return `${refText(node.reference)}#`;
      case 'invoke':return `${part(node.callee)}(${node.args.map(part).join(',')})`;
      case "reference":
        return refText(node);
      case "range": {
        const prefix = node.start.sheet === void 0 ? "" : `'${node.start.sheet.replaceAll("'", "''")}'!`;
        if (node.axis === "columns") return `${prefix}${node.start.columnAbsolute ? "$" : ""}${columnName(node.start.column)}:${node.end.columnAbsolute ? "$" : ""}${columnName(node.end.column)}`;
        if (node.axis === "rows") return `${prefix}${node.start.rowAbsolute ? "$" : ""}${node.start.row}:${node.end.rowAbsolute ? "$" : ""}${node.end.row}`;
        return `${refText(node.start)}:${refText(node.end, node.end.sheet !== node.start.sheet)}`;
      }
      case "unary":
        return node.operator === "%" ? `(${part(node.operand)})%` : `${node.operator}(${part(node.operand)})`;
      case "binary":
        return `(${part(node.left)}${node.operator}${part(node.right)})`;
      case "call":
        return `${node.explicitBuiltin&&boundNames.has(node.name)?node.name==='FILTER'||node.name==='SORT'?'_xlfn._xlws.':'_xlfn.':''}${node.name.toUpperCase()}(${node.args.map(part).join(",")})`;
    }
  };
  const source = `=${part(ast)}`;
  assert(source.length <= 8192, "limit", "Serialized formula exceeds length limit");
  return source;
}
export function localizeFormula(source: string, locale: string): string {
  const ast = parseFormula(source);
  const aliases = FORMULA_ALIASES[locale.split("-")[0]] ?? {};
  walkFormula(ast, (n) => {
    if (n.kind === "call") n.name = Object.entries(aliases).find(([, canonical3]) => canonical3 === n.name)?.[0] ?? n.name;
  });
  const canonical2 = serializeFormula(ast), separators = formulaSeparators(locale);
  let out = "", quoted = "", inArray=false;
  for (let i = 0; i < canonical2.length; i++) {
    const ch = canonical2[i];
    if (quoted) {
      out += ch;
      if (ch === quoted) {
        if (canonical2[i + 1] === quoted) out += canonical2[++i];
        else quoted = "";
      }
    } else if (ch === '"' || ch === "'") {
      quoted = ch;
      out += ch;
    } else if(ch==='{'){inArray=true;out+=ch;}
    else if(ch==='}'){inArray=false;out+=ch;}
    else if (ch === ",") out += inArray?(separators.decimal===','?'\\':','):separators.argument;
    else if(/[\p{L}_$\\]/u.test(ch)){
      const match=/^[\p{L}_$\\][\p{L}\p{N}_.$\\]*/u.exec(canonical2.slice(i))!;
      out+=match[0];i+=match[0].length-1;
    }else if(/[0-9]/.test(ch)||ch==='.'&&/[0-9]/.test(canonical2[i+1]??'')){
      const token=/^(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?/.exec(canonical2.slice(i))![0];
      out+=token.replace('.',separators.decimal);i+=token.length-1;
    }else out+=ch;
  }
  return out;
}
