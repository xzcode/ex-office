// SPDX-License-Identifier: MIT
/** SHT-03: scalar date/time functions, independent of locale and host timezone.
 * Explicit complete date/clock text is supported independently of locale.
 * Ambiguous regional text remains unsupported rather than guessed.
 * Normative behavior: Microsoft DATE/TIME/DAYS/WEEKDAY/EDATE/EOMONTH help;
 * MS-XLS 2.5.65 DateAsNum; MS-OI29500 2.1.1054 TIME.
 */
import type { CellValue } from '@office-ex/core';
import {formulaDateSerial} from './formula-temporal.js';

type Scalar = Exclude<CellValue, {kind:'formula'}>;
type ErrorValue = Extract<Scalar, {kind:'error'}>;
type Unsupported = {kind:'unsupported'};
type DateSystem = '1900'|'1904';
type Coerced = number|ErrorValue|Unsupported;
export const DATE_FUNCTIONS = ['DATE','TIME','YEAR','MONTH','DAY','HOUR','MINUTE','SECOND','WEEKDAY','DAYS','EDATE','EOMONTH'] as const;
const functionNames:ReadonlySet<string> = new Set(DATE_FUNCTIONS);
const unsupported = ():Unsupported => ({kind:'unsupported'});
const error = (value:ErrorValue['value']):ErrorValue => ({kind:'error',value});
const number = (value:number):Scalar => Number.isFinite(value) ? {kind:'number',value:value===0?0:value} : error('#NUM!');
const lastDay = (system:DateSystem):number => system==='1904'?2957003:2958465;
const validSerial = (value:number,system:DateSystem):boolean => value>=0&&value<lastDay(system)+1;
const dayMilliseconds = 86400000;
const monthStarts = [0,31,59,90,120,151,181,212,243,273,304,334];
const monthLengths = [31,28,31,30,31,30,31,31,30,31,30,31];
const isLeapYear = (year:number):boolean => year%4===0&&(year%100!==0||year%400===0);

function coerce(value:Scalar,system:DateSystem,dateText=false,allowTime=false):Coerced {
  if(value.kind==='error')return value;
  if(value.kind==='blank')return 0;
  if(value.kind==='boolean')return value.value?1:0;
  if(value.kind==='number')return Number.isFinite(value.value)?value.value:error('#NUM!');
  // Numeric strings retain existing scalar coercion. The explicit date
  // profile below never delegates to locale-sensitive Date.parse.
  const text=value.value.trim();
  if(/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(text)){
    const parsed=Number(text);return Number.isFinite(parsed)?parsed:error('#NUM!');
  }
  return dateText?formulaDateSerial(text,system,true,allowTime):error('#VALUE!');
}

/** Gregorian day number; month is normalized before calling. Arithmetic,
 * rather than the Date constructor, permits DATE's month/day overflow. */
function ordinal(year:number,month:number,day:number):number {
  const previous=year-1;
  return previous*365+Math.floor(previous/4)-Math.floor(previous/100)+Math.floor(previous/400)
    +monthStarts[month-1]!+(month>2&&isLeapYear(year)?1:0)+day;
}
const origin1900=ordinal(1899,12,31),origin1904=ordinal(1904,1,1);
function serialForDate(year:number,month:number,day:number,system:DateSystem):number {
  const realDay=ordinal(year,month,day);
  if(system==='1904')return realDay-origin1904;
  // The fictitious day is part of the serial axis. Adding an overflow day to
  // February 1 can therefore land on 60 without a Gregorian normalization.
  return realDay-origin1900+(year>1900||year===1900&&month>2?1:0);
}
function parts(serial:number,system:DateSystem):{year:number;month:number;day:number} {
  const whole=Math.floor(serial);
  if(system==='1900'){
    if(whole===0)return {year:1900,month:1,day:0};
    if(whole===60)return {year:1900,month:2,day:29};
  }
  const epoch=system==='1904'?Date.UTC(1904,0,1):Date.UTC(1899,11,31);
  const date=new Date(epoch+(whole-(system==='1900'&&whole>60?1:0))*dayMilliseconds);
  return {year:date.getUTCFullYear(),month:date.getUTCMonth()+1,day:date.getUTCDate()};
}
function normalizeMonth(year:number,month:number):{year:number;month:number} {
  const offset=month-1,carry=Math.floor(offset/12);
  return {year:year+carry,month:offset-carry*12+1};
}
function dateResult(serial:number,system:DateSystem):Scalar {
  return Number.isSafeInteger(serial)&&validSerial(serial,system)?number(serial):error('#NUM!');
}

/** Unknown names return undefined so callers can dispatch another family. */
export function evaluateDateFunction(name:string,args:readonly Scalar[],dateSystem:DateSystem):Scalar|Unsupported|undefined {
  name=name.toUpperCase();
  if(!functionNames.has(name))return undefined;
  const minimum=name==='DATE'||name==='TIME'?3:name==='DAYS'||name==='EDATE'||name==='EOMONTH'?2:1;
  const maximum=name==='WEEKDAY'?2:minimum;
  if(args.length<minimum||args.length>maximum)return error('#VALUE!');
  const argumentError=args.find((value):value is ErrorValue=>value.kind==='error');
  if(argumentError)return argumentError;

  // DAYS routes text through DATEVALUE, preserving the date-only
  // conversion rule rather than interpreting a numeric string as a serial.
  const values:number[]=[];
  for(let index=0;index<args.length;index++){
    const arg=args[index]!,acceptsDateText=name!=='DATE'&&name!=='TIME'&&(index===0||name==='DAYS');
    const value=name==='DAYS'&&arg.kind==='string'?formulaDateSerial(arg.value,dateSystem):
      coerce(arg,dateSystem,acceptsDateText,['HOUR','MINUTE','SECOND'].includes(name));
    if(typeof value!=='number')return value;
    values.push(value);
  }
  const first=values[0]!;

  if(name==='DATE'){
    let year=Math.trunc(first);
    const month=Math.trunc(values[1]!),day=Math.trunc(values[2]!);
    if(year<0||year>9999||!Number.isSafeInteger(month)||!Number.isSafeInteger(day))return error('#NUM!');
    if(year<1900)year+=1900;
    const normalized=normalizeMonth(year,month);
    const base=serialForDate(normalized.year,normalized.month,1,dateSystem);
    if(!Number.isSafeInteger(base))return error('#NUM!');
    return dateResult(base+day-1,dateSystem);
  }
  if(name==='TIME'){
    const [hours,minutes,seconds]=values.map(Math.trunc) as [number,number,number];
    if([hours,minutes,seconds].some(value=>value>32767||value< -32768))return error('#NUM!');
    const total=hours*3600+minutes*60+seconds;
    if(total<0)return error('#NUM!');
    return number((total%86400)/86400);
  }

  if(!validSerial(first,dateSystem))return error('#NUM!');
  if(name==='DAYS'){
    return validSerial(values[1]!,dateSystem)?number(first-values[1]!):error('#NUM!');
  }
  if(name==='HOUR'||name==='MINUTE'||name==='SECOND'){
    // Excel rounds to the nearest second before extracting clock components;
    // rounding the display or the date's integer part would change the result.
    // Keep binary64 operation order: boundary inputs can straddle a half second.
    const rounded=first+0.5/86400;
    const hours=(rounded-Math.floor(rounded))*24;
    const minutes=(hours-Math.floor(hours))*60;
    const seconds=(minutes-Math.floor(minutes))*60;
    return number(name==='HOUR'?Math.floor(hours):name==='MINUTE'?Math.floor(minutes):Math.floor(seconds));
  }
  if(name==='WEEKDAY'){
    const type=values.length===1?1:Math.trunc(values[1]!);
    if(type!==1&&type!==2&&type!==3&&(type<11||type>17))return error('#NUM!');
    // Before 1900-03-01 Excel intentionally keeps its historical weekday
    // offset; asking the host Gregorian calendar would be incompatible.
    const sunday=(Math.floor(first)+(dateSystem==='1904'?5:6))%7;
    if(type===1||type===17)return number(sunday+1);
    if(type===3)return number((sunday+6)%7);
    const start=type===2?1:type-10;
    return number((sunday-start+7)%7+1);
  }
  const calendar=parts(first,dateSystem);
  if(name==='YEAR')return number(calendar.year);
  if(name==='MONTH')return number(calendar.month);
  if(name==='DAY')return number(calendar.day);
  const offset=Math.trunc(values[1]!);
  if(!Number.isSafeInteger(offset))return error('#NUM!');
  const target=normalizeMonth(calendar.year,calendar.month+offset);
  if(target.year<1900||target.year>9999)return error('#NUM!');
  // Month arithmetic uses actual Gregorian month ends, including February
  // 1900. EOMONTH(60,0) is 59 even though DAY(60) is 29.
  const end=monthLengths[target.month-1]!+(target.month===2&&isLeapYear(target.year)?1:0);
  const day=name==='EOMONTH'?end:Math.min(calendar.day,end);
  return dateResult(serialForDate(target.year,target.month,day,dateSystem),dateSystem);
}
