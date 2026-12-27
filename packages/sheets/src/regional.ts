// SPDX-License-Identifier: MIT
/** I18N-03: explicit regional input profiles, not a locale guesser.
 * Only recognized numeric/date tokens are normalized; user text and formula
 * identifiers never pass through a whole-string normalization pipeline. */
import {numberFormatter,dateFormatter} from './intl-cache.js';
const marks=/[\u061c\u200e\u200f\u2066-\u2069]/g;
const stripMarks=(s:string)=>s.replace(marks,'');
const stripOuterMarks=(s:string)=>s.replace(/^[\u061c\u200e\u200f\u2066-\u2069]+|[\u061c\u200e\u200f\u2066-\u2069]+$/g,'');
const escape=(s:string)=>s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
const SPACE='[ \\u00a0\\u202f]';
const normalizeSpaces=(s:string)=>s.replace(/[\u00a0\u202f]/g,' ');
const NUM='(?:[0-9]+(?:\\.[0-9]*)?|\\.[0-9]+)(?:[eE][+-]?[0-9]+)?';
interface NumberRegion {
 readonly decimal:string;readonly group?:string;readonly minus:string;readonly plus:string;readonly percent:string;
 readonly digits:ReadonlyMap<string,string>;readonly primary:number;readonly secondary:number;
}
const profiles=new Map<string,NumberRegion>();
export function regionalNumberSymbols(locale:string):NumberRegion{
 const found=profiles.get(locale);if(found)return found;
 const integer=numberFormatter(locale,{maximumFractionDigits:0}).formatToParts(123456789012345);
 const chunks=integer.filter(p=>p.type==='integer').map(p=>Array.from(p.value).length);
 const sample=numberFormatter(locale,{signDisplay:'always'}).formatToParts(-1234.5);
 const result={
  decimal:sample.find(p=>p.type==='decimal')?.value??'.',
  group:integer.find(p=>p.type==='group')?.value,
  minus:sample.find(p=>p.type==='minusSign')?.value??'-',
  plus:numberFormatter(locale,{signDisplay:'always'}).formatToParts(1).find(p=>p.type==='plusSign')?.value??'+',
  percent:numberFormatter(locale,{style:'percent'}).formatToParts(1).find(p=>p.type==='percentSign')?.value??'%',
  digits:new Map(Array.from({length:10},(_,i)=>[numberFormatter(locale,{useGrouping:false}).format(i),String(i)])),
  primary:chunks.at(-1)??3,secondary:chunks.at(-2)??chunks.at(-1)??3
 };
 if(profiles.size>=128)profiles.delete(profiles.keys().next().value!);
 profiles.set(locale,result);return result;
}
export function normalizeRegionalDigits(value:string,locale:string):string{
 const {digits}=regionalNumberSymbols(locale);
 return Array.from(value).map(ch=>digits.get(ch)??ch).join('');
}
/** Parse one explicitly regional numeric token. Group lengths are checked as
 * strings, never by reformatting a rounded binary64 integer. */
export function regionalNumberInput(text:string,locale:string):{canonical:string;percent:boolean}|undefined{
 const p=regionalNumberSymbols(locale);
 let s=normalizeRegionalDigits(stripOuterMarks(text.trim()).trim(),locale);
 const suffix=[p.percent,'%'].find(sign=>s.endsWith(sign));
 const percentParts=numberFormatter(locale,{style:'percent'}).formatToParts(1);
 const prefixAllowed=percentParts.findIndex(x=>x.type==='percentSign')<percentParts.findIndex(x=>x.type==='integer');
 const prefix=!suffix&&prefixAllowed&&s.startsWith(p.percent)?p.percent:undefined;
 const percent=suffix!==undefined||prefix!==undefined;
 if(suffix)s=stripOuterMarks(s.slice(0,-suffix.length).trimEnd()).trimEnd();
 if(prefix)s=stripOuterMarks(s.slice(prefix.length).trimStart()).trimStart();
 if(p.minus!=='-')s=s.replaceAll(p.minus,'-');
 s=s.replaceAll('−','-');
 if(p.plus!=='+')s=s.replaceAll(p.plus,'+');
 const sign=/^[+-]/.test(s)?s[0]!:'';
 if(sign)s=s.slice(1);
 const chunks=s.split(p.decimal);
 if(chunks.length>2)return;
 let integer=chunks[0]!,fraction=chunks[1];
 if(p.group){
  const spaceGroup=/^[ \u00a0\u202f]$/.test(p.group);
  if(spaceGroup){integer=integer.replace(/[ \u00a0\u202f]/g,p.group);}
  if(integer.includes(p.group)){
   const groups=integer.split(p.group);
   if(groups.length<2||groups.some(g=>!/^\d+$/.test(g))||
      groups.at(-1)!.length!==p.primary||
      groups[0]!.length<1||groups[0]!.length>p.secondary||
      groups.slice(1,-1).some(g=>g.length!==p.secondary))return;
   integer=groups.join('');
  }
 }
 const canonical=sign+integer+(fraction===undefined?'':'.'+fraction);
 if(!new RegExp('^[+-]?'+NUM+'$').test(canonical))return;
 // In a decimal-comma profile a stray ASCII period is not a decimal
 // separator: it is either a validated group or invalid.
 if(p.decimal!=='.'&&(integer.includes('.')||fraction?.includes('.')))return;
 return {canonical,percent};
}
export function regionalNumericSource(value:number,locale:string):string{
 const p=regionalNumberSymbols(locale);
 return String(value).replace('.',p.decimal);
}
type DateParts={year:number;month:number;day:number;hour:number;minute:number;second:number;hasTime:boolean};
const datePatterns=new Map<string,{regex:RegExp;keys:('year'|'month'|'day')[]}>();
function datePattern(locale:string){
 const found=datePatterns.get(locale);if(found)return found;
 const parts=dateFormatter(locale,{calendar:'gregory',timeZone:'UTC',year:'numeric',month:'numeric',day:'numeric'}).formatToParts(new Date(Date.UTC(2024,10,27)));
 const keys:('year'|'month'|'day')[]=[];let pattern='';
 for(const p of parts){
  if(p.type==='year'||p.type==='month'||p.type==='day'){
   keys.push(p.type);pattern+=p.type==='year'?'([0-9]{4})':'([0-9]{1,2})';
  }else if(p.type==='literal'){
   const s=stripMarks(p.value);
   pattern+=s.split(/([ \u00a0\u202f]+)/).map(v=>/^[ \u00a0\u202f]+$/.test(v)?SPACE+'+':escape(v)).join('');
  }else return;
 }
 if(new Set(keys).size!==3)return;
 const result={regex:new RegExp('^'+pattern+'(?:[ T]+(.+))?$','u'),keys};
 if(datePatterns.size>=128)datePatterns.delete(datePatterns.keys().next().value!);
 datePatterns.set(locale,result);return result;
}
export function parseClockInput(input:string,locale?:string):{hour:number;minute:number;second:number}|undefined{
 const s=locale?normalizeSpaces(normalizeRegionalDigits(stripMarks(input).trim(),locale)):input.trim();
 let match=/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(s);
 if(match){
  const hour=Number(match[1]),minute=Number(match[2]),second=Number(match[3]??0);
  if(hour<=23&&minute<=59&&second<=59)return {hour,minute,second};
  return;
 }
 if(!locale)return;
 // AM/PM text is taken from the actual locale; both placement and literal
 // separators must match the locale's h12 pattern. No arbitrary Date.parse.
 const f=dateFormatter(locale,{calendar:'gregory',timeZone:'UTC',hour:'numeric',minute:'2-digit',second:'2-digit',hour12:true});
 const a=f.formatToParts(new Date(Date.UTC(2024,0,1,1,23,45))),b=f.formatToParts(new Date(Date.UTC(2024,0,1,13,23,45)));
 const am=normalizeSpaces(stripMarks(a.find(p=>p.type==='dayPeriod')?.value??'')),pm=normalizeSpaces(stripMarks(b.find(p=>p.type==='dayPeriod')?.value??''));
 if(!am||!pm||am.toLocaleLowerCase(locale)===pm.toLocaleLowerCase(locale))return;
 for(const seconds of [true,false]){
  const parts=seconds?a:dateFormatter(locale,{calendar:'gregory',timeZone:'UTC',hour:'numeric',minute:'2-digit',hour12:true}).formatToParts(new Date(Date.UTC(2024,0,1,1,23)));
  let pattern='';const keys:string[]=[];
  for(const p of parts){
   if(p.type==='hour'||p.type==='minute'||p.type==='second'){keys.push(p.type);pattern+=p.type==='hour'?'([0-9]{1,2})':'([0-9]{2})';}
   else if(p.type==='dayPeriod'){keys.push(p.type);pattern+='('+escape(am)+'|'+escape(pm)+')';}
   else if(p.type==='literal')pattern+=stripMarks(p.value).split(/([ \u00a0\u202f]+)/).map(v=>/^[ \u00a0\u202f]+$/.test(v)?SPACE+'+':escape(v)).join('');
  }
  match=new RegExp('^'+pattern+'$','iu').exec(s);
  if(!match)continue;
  const v=Object.fromEntries(keys.map((k,i)=>[k,match![i+1]!]));
  const hour=Number(v.hour),minute=Number(v.minute),second=Number(v.second??0);
  const h11=f.resolvedOptions().hourCycle==='h11';
  if(hour<(h11?0:1)||hour>(h11?11:12)||minute>59||second>59)return;
  return {hour:hour%12+(v.dayPeriod?.toLocaleLowerCase(locale)===pm.toLocaleLowerCase(locale)?12:0),minute,second};
 }
}
export function parseDateInput(input:string,locale?:string):DateParts|undefined{
 const s=locale?normalizeSpaces(normalizeRegionalDigits(stripMarks(input).trim(),locale)):input.trim();
 const iso=/^(\d{4})-(\d{2})-(\d{2})(?:[ T]+(.+))?$/.exec(s);
 let year:number,month:number,day:number,clock:string|undefined;
 if(iso){year=Number(iso[1]);month=Number(iso[2]);day=Number(iso[3]);clock=iso[4];}
 else{
  if(!locale)return;
  const p=datePattern(locale);const m=p?.regex.exec(s);
  if(!p||!m)return;
  const v=Object.fromEntries(p.keys.map((k,i)=>[k,Number(m[i+1])]));
  year=v.year;month=v.month;day=v.day;clock=m[4];
 }
 const time=clock===undefined?{hour:0,minute:0,second:0}:parseClockInput(clock,locale);
 if(!time)return;
 return {year,month,day,...time,hasTime:clock!==undefined};
}
/** Currency is an explicit number-format choice. ISO code is embedded in
 * the format, so later region changes never change the stored currency. */
const currencies:Readonly<Record<string,string>>=Object.freeze({
 US:'USD',GB:'GBP',AU:'AUD',CA:'CAD',NZ:'NZD',CN:'CNY',TW:'TWD',HK:'HKD',SG:'SGD',JP:'JPY',KR:'KRW',
 FR:'EUR',DE:'EUR',ES:'EUR',IT:'EUR',PT:'EUR',NL:'EUR',AT:'EUR',IE:'EUR',BE:'EUR',FI:'EUR',GR:'EUR',
 BR:'BRL',RU:'RUB',EG:'EGP',SA:'SAR',AE:'AED',IL:'ILS',IN:'INR',TH:'THB',VN:'VND',ID:'IDR',MY:'MYR',
 TR:'TRY',PL:'PLN',UA:'UAH',MX:'MXN',CH:'CHF'
});
export function regionalCurrencyFormat(locale:string):{currency:string;format:string}{
 const region=new Intl.Locale(locale).maximize().region??'';
 const currency=currencies[region]??'USD';
 const f=numberFormatter(locale,{style:'currency',currency,currencyDisplay:'code'});
 const parts=f.formatToParts(1234.5),first=parts.findIndex(p=>p.type==='integer'),last=parts.reduce((i,p,j)=>p.type==='integer'||p.type==='fraction'?j:i,-1);
 const affix=(p:typeof parts)=>{const s=stripMarks(p.map(v=>v.value).join(''));return s?'"'+s.replaceAll('"','')+'"':'';};
 const digits=f.resolvedOptions().maximumFractionDigits??2;
 return {currency,format:affix(parts.slice(0,first))+'#,##0'+(digits?'.'+'0'.repeat(digits):'')+affix(parts.slice(last+1))};
}

export function regionalCurrencyInput(text:string,locale:string,currency:string):string|undefined{
 if(!Object.values(currencies).includes(currency))return;
 const value=stripMarks(text).trim();
 // Require a matching explicit ISO code or locale currency symbol.
 // Numeric-only input is handled by the ordinary number parser.
 for(const display of ['code','symbol'] as const){
  const parts=numberFormatter(locale,{style:'currency',currency,currencyDisplay:display}).formatToParts(1234.5);
  const first=parts.findIndex(p=>p.type==='integer'),last=parts.reduce((i,p,j)=>p.type==='integer'||p.type==='fraction'?j:i,-1);
  const before=stripMarks(parts.slice(0,first).map(p=>p.value).join('')).trim();
  const after=stripMarks(parts.slice(last+1).map(p=>p.value).join('')).trim();
  if(!before&&!after)continue;
  let s=value,negative='';
  const sign=regionalNumberSymbols(locale).minus;
  if(s.startsWith('-')||s.startsWith(sign)){negative='-';s=s.slice(s.startsWith(sign)?sign.length:1).trimStart();}
  if(before){if(!s.startsWith(before))continue;s=s.slice(before.length).trimStart();}
  if(after){if(!s.endsWith(after))continue;s=s.slice(0,-after.length).trimEnd();}
  if(!s||s.startsWith('-')&&negative)continue;
  return negative+s;
 }
}
