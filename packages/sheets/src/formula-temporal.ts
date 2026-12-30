// SPDX-License-Identifier: MIT
/** Deterministic formula text profile: complete ISO or explicit English
 * day-month-year, optional 24-hour / AM-PM clock. No Date.parse, host
 * locale, timezone conversion, inferred current year or two-digit year. */
import {dateToSerial} from './calendar-serial.js';
type System='1900'|'1904';
type Invalid={kind:'error';value:'#VALUE!'};
type Unsupported={kind:'unsupported'};
export type FormulaTemporal={kind:'date';day:number;clock?:number}|{kind:'time';clock:number}|Invalid|Unsupported;
const invalid=():Invalid=>({kind:'error',value:'#VALUE!'});
const unsupported=():Unsupported=>({kind:'unsupported'});
const months=['january','february','march','april','may','june','july','august','september','october','november','december'];
function clock(text:string):number|Invalid|Unsupported{
 const m=/^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?(?:\s*(AM|PM))?$/i.exec(text.trim());
 if(!m)return unsupported();
 let h=Number(m[1]);const minute=Number(m[2]),second=Number(m[3]??0)+Number('0.'+(m[4]??'0'));
 const period=m[5]?.toUpperCase();
 if(minute>59||second>=60||(period?h<1||h>12:h>23))return invalid();
 if(period)h=h%12+(period==='PM'?12:0);
 return (h*3600+minute*60+second)/86400;
}
export function parseFormulaTemporal(text:string,system:System):FormulaTemporal{
 const t=text.trim();if(!t)return invalid();
 const iso=/^(\d{4})-(\d{2})-(\d{2})(?:[ T]+(.+))?$/.exec(t);
 const named=iso?null:/^(\d{1,2})-([A-Za-z]{3,9})-(\d{4})(?: +(.+))?$/.exec(t);
 if(iso||named){
  const monthName=named?.[2]?.toLowerCase();
  const month=iso?Number(iso[2]):months.findIndex(m=>m===monthName||m.slice(0,3)===monthName)+1;
  if(named&&!month)return unsupported();
  const year=Number(iso?.[1]??named?.[3]),day=Number(iso?.[3]??named?.[1]);
  let serial:number;
  try{serial=dateToSerial(year,month,day,system);}catch{return invalid();}
  if(serial<(system==='1900'?1:0)||serial>(system==='1904'?2957003:2958465))return invalid();
  const suffix=iso?.[4]??named?.[4];
  if(suffix===undefined)return {kind:'date',day:serial};
  const time=clock(suffix);return typeof time==='number'?{kind:'date',day:serial,clock:time}:time;
 }
 const time=clock(t);return typeof time==='number'?{kind:'time',clock:time}:time;
}
/** DATEVALUE discards the time portion; calendar coercion may use a
 * complete timestamp. Time-only coercion is explicitly opt-in. */
export function formulaDateSerial(text:string,system:System,includeClock=false,allowTime=false):number|Invalid|Unsupported{
 const value=parseFormulaTemporal(text,system);
 if(value.kind==='date')return value.day+(includeClock?value.clock??0:0);
 if(value.kind==='time')return allowTime?value.clock:invalid();
 return value;
}
