// SPDX-License-Identifier: MIT
/** The encodable subset of the MS-XLS 97–2003 Ftab. This is a format
 * capability, not a promise that every argument form has Excel parity.
 * https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/00b5dd7d-51ca-4938-b7b7-483fe0e5933b
 * Newer functions and Analysis ToolPak external add-in calls are deliberately
 * absent: they need different native records, not an invented function ID. */
export const BIFF8_FUNCTION_IDS:Readonly<Record<string,number>>=Object.freeze({
 COUNT:0,IF:1,ISNA:2,ISERROR:3,SUM:4,AVERAGE:5,MIN:6,MAX:7,NA:10,STDEV:12,
 SQRT:20,ABS:24,INT:25,SIGN:26,ROUND:27,INDEX:29,REPT:30,MID:31,LEN:32,
 TRUE:34,FALSE:35,AND:36,OR:37,NOT:38,MOD:39,VAR:46,MATCH:64,
 DATE:65,TIME:66,DAY:67,MONTH:68,YEAR:69,WEEKDAY:70,HOUR:71,MINUTE:72,SECOND:73,
 SEARCH:82,TYPE:86,CHOOSE:100,HLOOKUP:101,VLOOKUP:102,LOWER:112,UPPER:113,
 LEFT:115,RIGHT:116,EXACT:117,TRIM:118,REPLACE:119,SUBSTITUTE:120,FIND:124,
 ISERR:126,ISTEXT:127,ISNUMBER:128,ISBLANK:129,T:130,N:131,COUNTA:169,PRODUCT:183,
 ISNONTEXT:190,STDEVP:193,VARP:194,TRUNC:197,ISLOGICAL:198,ROUNDUP:212,ROUNDDOWN:213,
 MEDIAN:227,SUMPRODUCT:228,'ERROR.TYPE':261,LARGE:325,SMALL:326,CONCATENATE:336,
 POWER:337,SUMIF:345,COUNTIF:346,COUNTBLANK:347,
 NPV:11,SIN:15,COS:16,TAN:17,ATAN:18,PI:19,EXP:21,LN:22,LOG10:23,PV:56,FV:57,NPER:58,PMT:59,IRR:62,ATAN2:97,ASIN:98,ACOS:99,LOG:109,SLN:142,SYD:143,IPMT:167,PPMT:168,FACT:184,RANK:216,SINH:229,COSH:230,TANH:231,AVEDEV:269,COMBIN:276,CORREL:307,COVAR:308,FORECAST:309,INTERCEPT:311,PEARSON:312,RSQ:313,SLOPE:315,DEVSQ:318,SUMSQ:321,QUARTILE:327,PERCENTILE:328,RADIANS:342,DEGREES:343,
 DCOUNT:40,DSUM:41,DAVERAGE:42,DMIN:43,DMAX:44,DSTDEV:45,DVAR:47,RATE:60,MIRR:61,CHAR:111,PROPER:114,CODE:121,DDB:144,CLEAN:162,DPRODUCT:189,DSTDEVP:195,DVARP:196,DCOUNTA:199,DAYS360:220,ASINH:232,ACOSH:233,ATANH:234,DGET:235,DB:247,EVEN:279,FLOOR:285,CEILING:288,NORMDIST:293,NORMSDIST:294,NORMINV:295,NORMSINV:296,STANDARDIZE:297,ODD:298,GEOMEAN:319,HARMEAN:320,KURT:322,SKEW:323,MODE:330,ISPMT:350
});
/** Fixed functions use PtgFunc, variable functions use PtgFuncVar. */
export const BIFF8_FIXED_FUNCTION_ARITY:Readonly<Record<string,number>>=Object.freeze({
 ISNA:1,ISERROR:1,NA:0,SQRT:1,ABS:1,INT:1,SIGN:1,ROUND:2,REPT:2,MID:3,LEN:1,
 TRUE:0,FALSE:0,NOT:1,MOD:2,DATE:3,TIME:3,DAY:1,MONTH:1,YEAR:1,HOUR:1,MINUTE:1,SECOND:1,
 TYPE:1,LOWER:1,UPPER:1,EXACT:2,TRIM:1,REPLACE:4,ISERR:1,ISTEXT:1,ISNUMBER:1,
 ISBLANK:1,T:1,N:1,ISNONTEXT:1,ISLOGICAL:1,ROUNDUP:2,ROUNDDOWN:2,'ERROR.TYPE':1,
 LARGE:2,SMALL:2,POWER:2,COUNTIF:2,COUNTBLANK:1,
 SIN:1,COS:1,TAN:1,ATAN:1,PI:0,EXP:1,LN:1,LOG10:1,ATAN2:2,ASIN:1,ACOS:1,SLN:3,SYD:4,FACT:1,SINH:1,COSH:1,TANH:1,COMBIN:2,CORREL:2,COVAR:2,FORECAST:3,INTERCEPT:2,PEARSON:2,RSQ:2,SLOPE:2,QUARTILE:2,PERCENTILE:2,RADIANS:1,DEGREES:1,
 DCOUNT:3,DSUM:3,DAVERAGE:3,DMIN:3,DMAX:3,DSTDEV:3,DVAR:3,MIRR:3,CHAR:1,PROPER:1,CODE:1,CLEAN:1,DPRODUCT:3,DSTDEVP:3,DVARP:3,DCOUNTA:3,ASINH:1,ACOSH:1,ATANH:1,DGET:3,EVEN:1,FLOOR:2,CEILING:2,NORMDIST:4,NORMSDIST:1,NORMINV:3,NORMSINV:1,STANDARDIZE:3,ODD:1,ISPMT:4
});
/** Variable calls still have function-specific limits. IF is restricted to
 * the two-/three-argument forms implemented by our worksheet calculator. */
export const BIFF8_VARIABLE_FUNCTION_ARITY:Readonly<Record<string,readonly [number,number]>>=Object.freeze({
 COUNT:[1,30],IF:[2,3],SUM:[1,30],AVERAGE:[1,30],MIN:[1,30],MAX:[1,30],STDEV:[1,30],
 INDEX:[2,4],AND:[1,30],OR:[1,30],VAR:[1,30],MATCH:[2,3],WEEKDAY:[1,2],SEARCH:[2,3],
 CHOOSE:[2,30],HLOOKUP:[3,4],VLOOKUP:[3,4],LEFT:[1,2],RIGHT:[1,2],SUBSTITUTE:[3,4],
 FIND:[2,3],COUNTA:[1,30],PRODUCT:[1,30],STDEVP:[1,30],VARP:[1,30],TRUNC:[1,2],
 MEDIAN:[1,30],SUMPRODUCT:[1,30],CONCATENATE:[1,30],SUMIF:[2,3],
 NPV:[2,30],PV:[3,5],FV:[3,5],NPER:[3,5],PMT:[3,5],IRR:[1,2],LOG:[1,2],IPMT:[4,6],PPMT:[4,6],RANK:[2,3],AVEDEV:[1,30],DEVSQ:[1,30],SUMSQ:[1,30],
 RATE:[3,6],DDB:[4,5],DAYS360:[2,3],DB:[4,5],GEOMEAN:[1,30],HARMEAN:[1,30],KURT:[1,30],SKEW:[1,30],MODE:[1,30]
});

export type Biff8ArgumentKind='value'|'reference'|'reference-or-value'|'array';
const allReferenceOrValue=new Set(['COUNT','SUM','AVERAGE','MIN','MAX','STDEV','AND','OR','VAR','COUNTA','PRODUCT','STDEVP','VARP','MEDIAN','AVEDEV','DEVSQ','SUMSQ','GEOMEAN','HARMEAN','KURT','SKEW']);
/** Ftab ref/val requirements, with the implemented SUMPRODUCT rectangle
 * profile represented as array-class refs. The writer must validate the
 * expression at every position, including branches not currently evaluated. */
export function biff8ArgumentKind(name:string,index:number):Biff8ArgumentKind{
 if(['DCOUNT','DSUM','DAVERAGE','DMIN','DMAX','DSTDEV','DVAR','DPRODUCT','DSTDEVP','DVARP','DCOUNTA','DGET'].includes(name))return index===1?'reference-or-value':'reference';
 if(name==='MIRR'&&index===0)return 'reference';
 if(name==='MODE')return 'array';
 if(name==='SUMPRODUCT'||['CORREL','COVAR','INTERCEPT','PEARSON','RSQ','SLOPE'].includes(name)||name==='FORECAST'&&index>0)return 'array';
 if(name==='IRR'&&index===0||['QUARTILE','PERCENTILE'].includes(name)&&index===0||name==='RANK'&&index===1)return 'reference';
 if(name==='NPV'&&index>0)return 'reference-or-value';
 if(name==='COUNTBLANK'||name==='COUNTIF'&&index===0||name==='SUMIF'&&(index===0||index===2))return 'reference';
 if(allReferenceOrValue.has(name)||name==='IF'&&index>0||name==='CHOOSE'&&index>0||
   ['INDEX','LARGE','SMALL'].includes(name)&&index===0||name==='MATCH'&&index>0||
   ['HLOOKUP','VLOOKUP'].includes(name)&&(index===1||index===2))return 'reference-or-value';
 return 'value';
}
export function isLegacyFormulaFunction(name:string):boolean{
 return Object.hasOwn(BIFF8_FUNCTION_IDS,name.toUpperCase());
}
