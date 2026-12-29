// SPDX-License-Identifier: MIT
import {isSupportedFunction,canonicalFunctionName} from './formula.js';
import {M52_LINKS_FUNCTIONS} from './m52-links-catalog.js';
import {M52_TEXT_PIVOT_FUNCTIONS} from './m52-text-pivot-catalog.js';
import {M52_ENGINEERING_FUNCTIONS} from './m52-engineering-catalog.js';
import {M52_UTILITY_FUNCTIONS} from './m52-utility-catalog.js';
import {M52_FINANCE_FUNCTIONS} from './m52-finance-catalog.js';
import {M52_ARRAY_FUNCTIONS} from './m52-array-catalog.js';
import {M52_FUNCTIONS} from './m52-catalog.js';
import {M50_FUNCTIONS} from './m50-catalog.js';
import {M48_FUNCTIONS} from './m48-catalog.js';
import {M47_FUNCTIONS} from './m47-catalog.js';
import {M37_FUNCTIONS} from './m37-catalog.js';

export type FormulaFunctionCategory='math'|'statistical'|'logical'|'lookup'|'text'|'information'|'date'|'financial'|'engineering'|'database'|'cube';
export type FormulaFunctionScope='scalar-range'|'lookup-search'|'date-serial'|'dynamic-array'|'lexical'|'local-data';
/** Identifiers and examples are formula syntax, deliberately independent of UI locale. */
export interface FormulaFunctionInfo {
 readonly name:string;
 readonly category:FormulaFunctionCategory;
 readonly parameters:readonly string[];
 readonly example:string;
 readonly scope:FormulaFunctionScope;
}
const rows:readonly [string,FormulaFunctionCategory,string,string,FormulaFunctionScope?][]=[
 ['NOW','date','','=NOW()','date-serial'],
 ['TODAY','date','','=TODAY()','date-serial'],
 ['RAND','math','','=RAND()'],
 ['RANDBETWEEN','math','bottom, top','=RANDBETWEEN(1,100)'],
 ['INDIRECT','lookup','ref_text, [a1]','=INDIRECT("A1")'],
 ['OFFSET','lookup','reference, rows, cols, [height], [width]','=OFFSET(A1,1,0)'],
 ['SUM','math','number1, [number2], …','=SUM(A1:A10)'],
 ['AVERAGE','statistical','number1, [number2], …','=AVERAGE(A1:A10)'],
 ['MIN','statistical','number1, [number2], …','=MIN(A1:A10)'],
 ['MAX','statistical','number1, [number2], …','=MAX(A1:A10)'],
 ['COUNT','statistical','value1, [value2], …','=COUNT(A1:A10)'],
 ['COUNTA','statistical','value1, [value2], …','=COUNTA(A1:A10)'],
 ['IF','logical','logical_test, value_if_true, [value_if_false]','=IF(A1>0,"Yes","No")'],
 ['AND','logical','logical1, [logical2], …','=AND(A1>0,B1>0)'],
 ['OR','logical','logical1, [logical2], …','=OR(A1>0,B1>0)'],
 ['NOT','logical','logical','=NOT(A1>0)'],
 ['ROUND','math','number, num_digits','=ROUND(1.475,2)'],
 ['ABS','math','number','=ABS(-10)'],
 ['IFERROR','logical','value, value_if_error','=IFERROR(A1/B1,0)'],
 ['IFNA','logical','value, value_if_na','=IFNA(MATCH(A1,B1:B10,0),0)'],
 ['IFS','logical','logical_test1, value_if_true1, [logical_test2], [value_if_true2], …','=IFS(A1>10,"A",TRUE,"B")'],
 ['SWITCH','logical','expression, value1, result1, [value2], [result2], …, [default]','=SWITCH(A1,1,"A",2,"B","C")'],
 ['XOR','logical','logical1, [logical2], …','=XOR(A1>0,B1>0)'],
 ['TRUE','logical','','=TRUE()'],
 ['FALSE','logical','','=FALSE()'],
 ['ISNUMBER','information','value','=ISNUMBER(A1)'],
 ['ISTEXT','information','value','=ISTEXT(A1)'],
 ['ISNONTEXT','information','value','=ISNONTEXT(A1)'],
 ['ISLOGICAL','information','value','=ISLOGICAL(A1)'],
 ['ISBLANK','information','value','=ISBLANK(A1)'],
 ['ISERROR','information','value','=ISERROR(A1)'],
 ['ISERR','information','value','=ISERR(A1)'],
 ['ISNA','information','value','=ISNA(A1)'],
 ['ISEVEN','information','number','=ISEVEN(A1)'],
 ['ISODD','information','number','=ISODD(A1)'],
 ['NA','information','','=NA()'],
 ['N','information','value','=N(TRUE)'],
 ['T','information','value','=T(A1)'],
 ['TYPE','information','value','=TYPE(A1)'],
 ['ERROR.TYPE','information','error_val','=ERROR.TYPE(1/0)'],
 ['PRODUCT','math','number1, [number2], …','=PRODUCT(A1:A10)'],
 ['INT','math','number','=INT(-3.2)'],
 ['MOD','math','number, divisor','=MOD(7,3)'],
 ['ROUNDUP','math','number, num_digits','=ROUNDUP(3.14159,2)'],
 ['ROUNDDOWN','math','number, num_digits','=ROUNDDOWN(3.14159,2)'],
 ['TRUNC','math','number, [num_digits]','=TRUNC(3.14159,2)'],
 ['SIGN','math','number','=SIGN(-10)'],
 ['SQRT','math','number','=SQRT(16)'],
 ['POWER','math','number, power','=POWER(2,3)'],
 ['LEN','text','text','=LEN("Excel")'],
 ['LEFT','text','text, [num_chars]','=LEFT("Excel",2)'],
 ['RIGHT','text','text, [num_chars]','=RIGHT("Excel",2)'],
 ['MID','text','text, start_num, num_chars','=MID("Excel",2,3)'],
 ['UPPER','text','text','=UPPER("text")'],
 ['LOWER','text','text','=LOWER("TEXT")'],
 ['TRIM','text','text','=TRIM("  text  ")'],
 ['CONCATENATE','text','text1, [text2], …','=CONCATENATE(A1," ",B1)'],
 ['COUNTBLANK','statistical','range','=COUNTBLANK(A1:A10)'],
 ['COUNTIF','statistical','range, criteria','=COUNTIF(A1:A10,">0")'],
 ['COUNTIFS','statistical','criteria_range1, criteria1, [criteria_range2], [criteria2], …','=COUNTIFS(A1:A10,">0",B1:B10,"Yes")'],
 ['SUMIF','math','range, criteria, [sum_range]','=SUMIF(A1:A10,">0",B1:B10)'],
 ['SUMIFS','math','sum_range, criteria_range1, criteria1, [criteria_range2], [criteria2], …','=SUMIFS(B1:B10,A1:A10,">0")'],
 ['AVERAGEIF','statistical','range, criteria, [average_range]','=AVERAGEIF(A1:A10,">0",B1:B10)'],
 ['AVERAGEIFS','statistical','average_range, criteria_range1, criteria1, [criteria_range2], [criteria2], …','=AVERAGEIFS(B1:B10,A1:A10,">0")'],
 ['MAXIFS','statistical','max_range, criteria_range1, criteria1, [criteria_range2], [criteria2], …','=MAXIFS(B1:B10,A1:A10,">0")'],
 ['MINIFS','statistical','min_range, criteria_range1, criteria1, [criteria_range2], [criteria2], …','=MINIFS(B1:B10,A1:A10,">0")'],
 ['VLOOKUP','lookup','lookup_value, table_array, col_index_num, [range_lookup]','=VLOOKUP(A1,B1:D10,2,FALSE)'],
 ['HLOOKUP','lookup','lookup_value, table_array, row_index_num, [range_lookup]','=HLOOKUP(A1,B1:K3,2,FALSE)'],
 ['MATCH','lookup','lookup_value, lookup_array, [match_type]','=MATCH(A1,B1:B10,0)'],
 ['INDEX','lookup','array, row_num, [column_num]','=INDEX(A1:C10,2,3)'],
 ['CHOOSE','lookup','index_num, value1, [value2], …','=CHOOSE(2,"A","B","C")'],
 ['XLOOKUP','lookup','lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]','=XLOOKUP(A1,B1:B10,C1:C10,"",0,1)','lookup-search'],
 ['XMATCH','lookup','lookup_value, lookup_array, [match_mode], [search_mode]','=XMATCH(A1,B1:B10,0,1)','lookup-search'],
 ['MEDIAN','statistical','number1, [number2], …','=MEDIAN(A1:A10)'],
 ['LARGE','statistical','array, k','=LARGE(A1:A10,2)'],
 ['SMALL','statistical','array, k','=SMALL(A1:A10,2)'],
 ['STDEV','statistical','number1, [number2], …','=STDEV(A1:A10)'],
 ['STDEVP','statistical','number1, [number2], …','=STDEVP(A1:A10)'],
 ['VAR','statistical','number1, [number2], …','=VAR(A1:A10)'],
 ['VARP','statistical','number1, [number2], …','=VARP(A1:A10)'],
 ['STDEV.S','statistical','number1, [number2], …','=STDEV.S(A1:A10)'],
 ['STDEV.P','statistical','number1, [number2], …','=STDEV.P(A1:A10)'],
 ['VAR.S','statistical','number1, [number2], …','=VAR.S(A1:A10)'],
 ['VAR.P','statistical','number1, [number2], …','=VAR.P(A1:A10)'],
 ['SUMPRODUCT','math','array1, [array2], …','=SUMPRODUCT(A1:A10,B1:B10)'],
 ['EXACT','text','text1, text2','=EXACT(A1,B1)'],
 ['SUBSTITUTE','text','text, old_text, new_text, [instance_num]','=SUBSTITUTE(A1,"old","new")'],
 ['REPLACE','text','old_text, start_num, num_chars, new_text','=REPLACE("abc",2,1,"X")'],
 ['FIND','text','find_text, within_text, [start_num]','=FIND("x","Excel")'],
 ['SEARCH','text','find_text, within_text, [start_num]','=SEARCH("x","Excel")'],
 ['REPT','text','text, number_times','=REPT("*",3)'],
 ['DATE','date','year, month, day','=DATE(2026,12,23)','date-serial'],
 ['TIME','date','hour, minute, second','=TIME(9,30,0)','date-serial'],
 ['YEAR','date','serial_number','=YEAR(DATE(2026,12,23))','date-serial'],
 ['MONTH','date','serial_number','=MONTH(DATE(2026,12,23))','date-serial'],
 ['DAY','date','serial_number','=DAY(DATE(2026,12,23))','date-serial'],
 ['HOUR','date','serial_number','=HOUR(TIME(9,30,0))','date-serial'],
 ['MINUTE','date','serial_number','=MINUTE(TIME(9,30,0))','date-serial'],
 ['SECOND','date','serial_number','=SECOND(TIME(9,30,15))','date-serial'],
 ['WEEKDAY','date','serial_number, [return_type]','=WEEKDAY(DATE(2026,12,23),2)','date-serial'],
 ['DAYS','date','end_date, start_date','=DAYS(DATE(2026,12,23),DATE(2026,12,1))','date-serial'],
 ['EDATE','date','start_date, months','=EDATE(DATE(2026,12,23),1)','date-serial'],
 ['EOMONTH','date','start_date, months','=EOMONTH(DATE(2026,12,23),0)','date-serial'],
 ['FILTER','lookup','array, include, [if_empty]','=FILTER(A1:C10,B1:B10>0,"")','dynamic-array'],
 ['SORT','lookup','array, [sort_index], [sort_order], [by_col]','=SORT(A1:C10,2,-1)','dynamic-array'],
 ['SORTBY','lookup','array, by_array1, [sort_order1], [by_array2], [sort_order2], …','=SORTBY(A1:C10,B1:B10,-1)','dynamic-array'],
 ['UNIQUE','lookup','array, [by_col], [exactly_once]','=UNIQUE(A1:A10)','dynamic-array'],
 ['SEQUENCE','math','[rows], [columns], [start], [step]','=SEQUENCE(4,3,1,1)','dynamic-array'],
 ['TRANSPOSE','lookup','array','=TRANSPOSE(A1:C2)','dynamic-array'],
 ['LET','logical','name1, name_value1, …, calculation','=LET(total,SUM(A1:A10),total*2)','lexical'],
 ['LAMBDA','logical','[parameter1], …, calculation','=LAMBDA(amount,amount*2)(5)','lexical'],
 ['TAKE','lookup','array, [rows], [columns]','=TAKE(A1:C10,2)','dynamic-array'],
 ['DROP','lookup','array, [rows], [columns]','=DROP(A1:C10,1)','dynamic-array'],
 ['HSTACK','lookup','array1, [array2], …','=HSTACK(A1:A3,C1:C3)','dynamic-array'],
 ['VSTACK','lookup','array1, [array2], …','=VSTACK(A1:C2,A4:C6)','dynamic-array'],
 ['CHOOSECOLS','lookup','array, col_num1, [col_num2], …','=CHOOSECOLS(A1:C10,3,1)','dynamic-array'],
 ['CHOOSEROWS','lookup','array, row_num1, [row_num2], …','=CHOOSEROWS(A1:C10,1,-1)','dynamic-array'],
 ['EXPAND','lookup','array, [rows], [columns], [pad_with]','=EXPAND(A1:B2,3,3,0)','dynamic-array'],
 ['TOCOL','lookup','array, [ignore], [scan_by_column]','=TOCOL(A1:C3,1,TRUE)','dynamic-array'],
 ['TOROW','lookup','array, [ignore], [scan_by_column]','=TOROW(A1:C3,0,FALSE)','dynamic-array'],
 ['WRAPROWS','lookup','vector, wrap_count, [pad_with]','=WRAPROWS(A1:A7,3,0)','dynamic-array'],
 ['WRAPCOLS','lookup','vector, wrap_count, [pad_with]','=WRAPCOLS(A1:A7,3,0)','dynamic-array'],
 ['MAP','logical','array1, [array2], …, lambda','=MAP(A1:A3,LAMBDA(x,x*2))','lexical'],
 ['REDUCE','logical','[initial_value], array, lambda','=REDUCE(0,A1:A3,LAMBDA(acc,item,acc+item))','lexical'],
 ['SCAN','logical','[initial_value], array, lambda','=SCAN(0,A1:A3,LAMBDA(acc,item,acc+item))','lexical'],
 ['BYROW','logical','array, lambda','=BYROW(A1:C3,LAMBDA(items,SUM(items)))','lexical'],
 ['BYCOL','logical','array, lambda','=BYCOL(A1:C3,LAMBDA(items,MAX(items)))','lexical'],
 ['MAKEARRAY','logical','rows, columns, lambda','=MAKEARRAY(3,3,LAMBDA(rr,cc,rr*cc))','lexical']
];
export const FORMULA_FUNCTION_CATALOG:readonly FormulaFunctionInfo[]=Object.freeze([...rows,...[...M37_FUNCTIONS,...M47_FUNCTIONS,...M48_FUNCTIONS,...M50_FUNCTIONS,...M52_FUNCTIONS,...M52_ARRAY_FUNCTIONS,...M52_FINANCE_FUNCTIONS,...M52_UTILITY_FUNCTIONS,...M52_ENGINEERING_FUNCTIONS,...M52_TEXT_PIVOT_FUNCTIONS,...M52_LINKS_FUNCTIONS].map(f=>[f.name,f.category,f.parameters,f.example,f.category==='cube'||f.name==='RTD'?'local-data':f.category==='date'||'date'in f&&f.date?'date-serial':'array'in f&&f.array?'dynamic-array':'scalar-range'] as const)].map(([name,category,parameters,example,scope])=>Object.freeze({name,category,parameters:Object.freeze(parameters?parameters.split(', '):[]),example,scope:scope??'scalar-range'})));
export const FORMULA_FUNCTION_CATEGORIES:readonly FormulaFunctionCategory[]=Object.freeze(['math','statistical','logical','lookup','text','information','date','financial','engineering','database','cube']);
export function formulaFunctionInfo(name:string):FormulaFunctionInfo|undefined{return FORMULA_FUNCTION_CATALOG.find(f=>f.name===canonicalFunctionName(name)&&isSupportedFunction(f.name));}
/** Only implemented entries are offered; metadata is not proof of full Excel parity. */
export function availableFormulaFunctions():readonly FormulaFunctionInfo[]{return FORMULA_FUNCTION_CATALOG.filter(f=>isSupportedFunction(f.name));}
