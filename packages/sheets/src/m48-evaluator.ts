// SPDX-License-Identifier: MIT
/** Original bounded third family. Reference metadata is handled by the
 * workbook evaluator so no formula text or hidden data are exposed. */
import {StableMoments,StablePairedMoments,StableSum} from './numerical-stability.js';
import type {CellValue} from '@office-ex/core';
import {serialToDate,formatCellValue,isSupportedNumberFormat} from './formatting.js';
import {parseFormulaTemporal,formulaDateSerial} from './formula-temporal.js';
import {decimalTextNumber,roundDecimal} from './decimal-stability.js';
import {evaluateM37Scalar,type M37Result} from './m37-evaluator.js';
import {type M47Input} from './m47-evaluator.js';
import {DISTRIBUTIONS,distribution} from './m48-statistics.js';
import {complexScalar,complexCollection,convertUnit} from './m48-engineering.js';
import {columnName} from './formula.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Err=Extract<Scalar,{kind:'error'}>;
type Unsupported={kind:'unsupported'};
type Tick=()=>void;
type System='1900'|'1904';
const err=(value:Err['value']):Err=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const str=(value:string):Scalar=>value.length<=32767?{kind:'string',value}:err('#VALUE!');
const unsupported=():Unsupported=>({kind:'unsupported'});
const text=(v:Scalar|undefined)=>v===undefined||v.kind==='blank'?'':v.kind==='boolean'?v.value?'TRUE':'FALSE':String(v.value);
function numeric(v:Scalar|undefined,fallback=0):number|Err{
 if(v===undefined)return fallback;if(v.kind==='blank')return 0;if(v.kind==='number')return v.value;if(v.kind==='boolean')return Number(v.value);if(v.kind==='error')return v;
 if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(v.value.trim()))return err('#VALUE!');
 const n=Number(v.value);return Number.isFinite(n)?n:err('#NUM!');
}
function logical(v:Scalar|undefined,fallback=false):boolean|Err{
 if(v===undefined)return fallback;if(v.kind==='error')return v;if(v.kind==='blank')return false;if(v.kind==='number')return v.value!==0;if(v.kind==='boolean')return v.value;
 if(/^true$/i.test(v.value))return true;if(/^false$/i.test(v.value))return false;return err('#VALUE!');
}
const list=(v:M47Input|undefined):readonly Scalar[]=>!v?[]:'values'in v?v.values:v.value===undefined?[]:[v.value];
const atom=(v:M47Input|undefined)=>v&&'value'in v?v.value:undefined;
const lastDate=(s:System)=>s==='1904'?2957003:2958465;
function date(v:Scalar|undefined,s:System):number|Err|Unsupported{
 const n=v?.kind==='string'?formulaDateSerial(v.value,s):numeric(v);if(typeof n!=='number')return n;
 return n<0||n>=lastDate(s)+1?err('#NUM!'):s==='1900'&&n<367?unsupported():Math.floor(n);
}
function dateText(v:Scalar|undefined,s:System):M37Result{
 if(v?.kind!=='string')return err('#VALUE!');
 const value=formulaDateSerial(v.value,s);return typeof value==='number'?num(value):value;
}
function timeText(v:Scalar|undefined,s:System):M37Result{
 if(v?.kind!=='string')return err('#VALUE!');
 const value=parseFormulaTemporal(v.value,s);
 if(value.kind==='date'||value.kind==='time')return value.clock===undefined?unsupported():num(value.clock);
 return value;
}
function numberText(v:string,decimal:string,group:string,allowEmpty:boolean):M37Result{
 if(decimal.length!==1||group.length!==1||decimal===group||/[\d%+\-]/.test(decimal+group))return err('#VALUE!');
 let t=v.replace(/ /g,'');if(!t)return allowEmpty?num(0):err('#VALUE!');
 let end=t.length;while(end>0&&t.charCodeAt(end-1)===37)end--;const pct=t.length-end;if(pct)t=t.slice(0,end);if(!t||t.includes('%'))return err('#VALUE!');
 const parts=t.split(decimal);if(parts.length>2||parts[1]?.includes(group))return err('#VALUE!');
 const whole=parts[0]!;
 // Group separators are allowed in the integer part, never the
 // fractional or scientific exponent part.
 if(!/[eE]/.test(group)){
  const e=whole.search(/[eE]/);if(e>=0&&(parts.length>1||whole.slice(e).includes(group)))return err('#VALUE!');
 }
 const canon=whole.split(group).join('')+(parts.length===2?'.'+parts[1]:'');
 if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(canon))return err('#VALUE!');
 return num(decimalTextNumber(canon,-2*pct));
}
const romanTable:readonly [number,string][]=[[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']];
function roman(n:number){let out='';for(const [value,letters]of romanTable)while(n>=value){n-=value;out+=letters;}return out;}
function yearFraction(x:number,y:number,basis:number,s:System):M37Result{
 const a=Math.min(x,y),b=Math.max(x,y);
 if(a===b)return num(0);
 if(basis===2||basis===3)return num((b-a)/(basis===2?360:365));
 const da=serialToDate(a,s),db=serialToDate(b,s);
 if(basis===0||basis===4){
  // Preserve the verified DAYS360 behavior for non-February month-end
  // profiles; YEARFRAC basis 0 has a separate known end-of-February quirk.
  if(basis===0&&(da.month===2&&da.day>=28||db.month===2&&db.day>=28))return unsupported();
  let p=da.day,q=db.day;
  if(basis===4){p=Math.min(p,30);q=Math.min(q,30);}else{if(p===31)p=30;if(q===31&&p>=30)q=30;}
  return num(((db.year-da.year)*360+(db.month-da.month)*30+q-p)/360);
 }
 if(basis===1){
  // Same-year Actual/Actual is unambiguous; spanning-year Excel
  // conventions need reference-office comparison and stay protected.
  if(da.year!==db.year)return unsupported();
  const leap=da.year%4===0&&(da.year%100!==0||da.year%400===0);return num((b-a)/(leap?366:365));
 }
 return err('#NUM!');
}
const flagIndex:Readonly<Record<string,number>>={BINOMDIST:3,'BINOM.DIST':3,POISSON:2,'POISSON.DIST':2,EXPONDIST:2,'EXPON.DIST':2,WEIBULL:3,'WEIBULL.DIST':3,'LOGNORM.DIST':3,'NEGBINOM.DIST':3,'HYPGEOM.DIST':4};
export function evaluateM48Scalar(name:string,args:readonly (Scalar|undefined)[],s:System,tick:Tick):M37Result{
 // if_not_found may be an error even when a delimiter is present; its
 // evaluation is bounded to the selected result (ordinary scalar errors).
 const firstError=args.slice(0,name==='TEXTBEFORE'||name==='TEXTAFTER'?5:args.length).find((v):v is Err=>v?.kind==='error');if(firstError)return firstError;
 if(name==='COMPLEX'||name.startsWith('IM'))return complexScalar(name,args,numeric);
 if(name==='CONVERT'){const n=numeric(args[0]);return typeof n==='number'?convertUnit(n,text(args[1]),text(args[2])):n;}
 if(name==='DATEVALUE')return dateText(args[0],s);
 if(name==='TIMEVALUE')return timeText(args[0],s);
 if(name==='DATEDIF'||name==='YEARFRAC'){
  const a=date(args[0],s),b=date(args[1],s);if(typeof a!=='number')return a;if(typeof b!=='number')return b;
  if(name==='YEARFRAC'){const basis=numeric(args[2]);return typeof basis==='number'?yearFraction(a,b,Math.trunc(basis),s):basis;}
  if(b<a)return err('#NUM!');const x=serialToDate(a,s),y=serialToDate(b,s),months=(y.year-x.year)*12+y.month-x.month-Number(y.day<x.day);
  switch(text(args[2]).toUpperCase()){case 'D':return num(b-a);case 'Y':return num(Math.floor(months/12));case 'M':return num(months);case 'YM':return num(months%12);case 'MD':case 'YD':return unsupported();default:return err('#NUM!');}
 }
 if(name==='VALUE'||name==='NUMBERVALUE'){
  const v=args[0];if(v?.kind==='number')return v;if(v?.kind==='boolean')return err('#VALUE!');
  if(name==='VALUE'){
   const t=text(v).trim(),temporal=parseFormulaTemporal(t,s);
   if(temporal.kind==='date')return num(temporal.day+(temporal.clock??0));
   if(temporal.kind==='time')return num(temporal.clock);
   if(temporal.kind==='error')return temporal;
   if(/^\d{1,4}[/:]/.test(t)||/^\d{4}-\d{2}-\d{2}/.test(t)||/^\d{1,2}-[A-Za-z]/.test(t))return unsupported();
   // Explicit canonical English numeric subset. Locale-dependent currency
   // strings are not guessed from the process locale.
   return numberText(t,'.',',',false);
  }
  const dec=args[1]===undefined?'.':text(args[1])[0]??'',group=args[2]===undefined?',':text(args[2])[0]??'';
  return numberText(text(v),dec,group,true);
 }
 if(name==='TEXT'){
  const v=numeric(args[0]),format=text(args[1]);if(typeof v!=='number')return v;
  if(format.length>255||!isSupportedNumberFormat(format)||format==='@'||/\[|\?/.test(format))return unsupported();
  try{const out=formatCellValue({kind:'number',value:v},format,{locale:'en-US',dateSystem:s});return out==='########'?unsupported():str(out);}catch{return unsupported();}
 }
 if(name==='TEXTBEFORE'||name==='TEXTAFTER'){
  const original=text(args[0]),delimiter=text(args[1]),n=numeric(args[2],1),mode=numeric(args[3]),end=numeric(args[4]);
  if(typeof n!=='number')return n;if(typeof mode!=='number')return mode;if(typeof end!=='number')return end;
  const count=Math.trunc(n),before=name==='TEXTBEFORE';if(count===0||![0,1].includes(mode)||![0,1].includes(end))return err('#VALUE!');
  if(!original)return str('');
  if(!delimiter)return str((count>0)===before?'':original);
  if(Math.abs(count)>original.length)return err('#VALUE!');
  const hay=mode?original.toUpperCase():original,needle=mode?delimiter.toUpperCase():delimiter;
  if(hay.length!==original.length||needle.length!==delimiter.length)return unsupported();
  const found:number[]=[];if(count>0){let start=0;for(let i=0;i<count;i++){tick();const j=hay.indexOf(needle,start);if(j<0)break;found.push(j);start=j+needle.length;}}
  else{let start=hay.length-needle.length;for(let i=0;i< -count&&start>=0;i++){tick();const j=hay.lastIndexOf(needle,start);if(j<0)break;found.push(j);start=j-needle.length;}}
  let pos:number|undefined,offset=delimiter.length;
  if(found.length===Math.abs(count))pos=found.at(-1);else if(end===1&&found.length+1===Math.abs(count)){pos=count>0?original.length:0;offset=0;}
  if(pos===undefined)return args[5]??err('#N/A');
  return str(before?original.slice(0,pos):original.slice(pos+offset));
 }
 if(name==='ADDRESS'){
  const row=numeric(args[0]),col=numeric(args[1]),abs=numeric(args[2],1),a1=logical(args[3],true);if(typeof row!=='number')return row;if(typeof col!=='number')return col;if(typeof abs!=='number')return abs;if(typeof a1!=='boolean')return a1;
  const r=Math.trunc(row),c=Math.trunc(col),mode=Math.trunc(abs);
  if(r<1||r>1048576||c<1||c>16384||![1,2,3,4].includes(mode))return err('#VALUE!');
  const raw=text(args[4]),prefix=raw?(/^[A-Za-z_][A-Za-z0-9_.]*$/.test(raw)?raw:"'"+raw.replaceAll("'","''")+"'")+'!':'';
  const ar=mode===1||mode===2,ac=mode===1||mode===3;
  return str(prefix+(a1?(ac?'$':'')+columnName(c)+(ar?'$':'')+r:'R'+(ar?r:'['+r+']')+'C'+(ac?c:'['+c+']')));
 }
 if(name==='ARABIC'){
  let v=text(args[0]).trim().toUpperCase(),negative=v.startsWith('-');if(negative)v=v.slice(1);
  if(!v)return num(0);let n=0;for(const [value,letters]of romanTable)while(v.startsWith(letters)){tick();n+=value;v=v.slice(letters.length);}
  const original=text(args[0]).trim().toUpperCase().replace(/^-/,'');if(v||n>3999||roman(n)!==original)return unsupported();return num(negative?-n:n);
 }
 const vals:number[]=[];
 for(const [i,v]of args.entries()){
  if(i===flagIndex[name]||name==='FIXED'&&i===2){const flag=logical(v);if(typeof flag!=='boolean')return flag;vals.push(Number(flag));}
  else {const n=numeric(v);if(typeof n!=='number')return n;vals.push(n);}
 }
 const [a=0,b=0,c=0,d=0,e=0,f=0]=vals;
 if(DISTRIBUTIONS.has(name))return distribution(name,vals,tick);
 switch(name){
 case 'PERMUT':case 'PERMUTATIONA':{const n=Math.trunc(a),k=Math.trunc(b);if(a<0||b<0||name==='PERMUT'&&k>n||!Number.isSafeInteger(n)||!Number.isSafeInteger(k))return err('#NUM!');
  if(name==='PERMUTATIONA')return num(n**k);let out=1;for(let i=0;i<k;i++){tick();out*=n-i;if(!Number.isFinite(out))return err('#NUM!');}return num(out);}
 case 'ROMAN':{const n=Math.trunc(a);if(a<0||n>3999)return err('#VALUE!');if(b!==0)return unsupported();return str(roman(n));}
 case 'FIXED':{const digits=Math.trunc(args[1]===undefined?2:b);if(digits>20||digits< -15)return unsupported();const n=digits<0?roundDecimal(a,digits):a;if(!Number.isFinite(n))return err('#NUM!');
  return str(new Intl.NumberFormat('en-US',{useGrouping:c===0,minimumFractionDigits:Math.max(0,digits),maximumFractionDigits:Math.max(0,digits)}).format(n));}
 case 'DOLLARDE':case 'DOLLARFR':{const n=Math.trunc(b);if(b<0)return err('#NUM!');if(n<1)return err('#DIV/0!');const magnitude=Math.abs(a),whole=Math.floor(magnitude),part=magnitude-whole,base=10**String(n).length;return num(Math.sign(a)*(whole+(name==='DOLLARDE'?part*base/n:part*n/base)));}
 case 'CUMIPMT':case 'CUMPRINC':{
  if(a<=0||b<=0||c<=0||d<1||e<d||e>b||![0,1].includes(f))return err('#NUM!');
  if(!Number.isInteger(b)||!Number.isInteger(d)||!Number.isInteger(e)||e-d+1>10000)return unsupported();
  const total=new StableSum();for(let period=d;period<=e;period++){tick();const value=evaluateM37Scalar(name==='CUMIPMT'?'IPMT':'PPMT',[a,period,b,c,0,f].map(value=>({kind:'number',value})),s,tick);
   if(value.kind!=='number')return value;total.add(value.value);}return num(total.value);
 }
 default:return unsupported();
 }
}
const aStats=new Set(['AVERAGEA','MAXA','MINA','VARA','VARPA','STDEVA','STDEVPA']);
const paired=new Set(['SUMX2MY2','SUMX2PY2','SUMXMY2','STEYX']);
export function m48Collection(name:string,index:number):boolean{
 return aStats.has(name)||paired.has(name)||['MULTINOMIAL','IMSUM','IMPRODUCT'].includes(name)||name==='TRIMMEAN'&&index===0||name==='SERIESSUM'&&index===3;
}
export function m48Dense(name:string,index:number):boolean{return paired.has(name)||name==='SERIESSUM'&&index===3;}
function gather(args:readonly M47Input[],tick:Tick,aMode=false):number[]|Err{
 const out:number[]=[];
 for(const a of args)for(const v of list(a)){
  tick();if(v.kind==='error')return v;if(v.kind==='blank')continue;
  if(v.kind==='number'){out.push(v.value);continue;}
  if(aMode){if(v.kind==='boolean')out.push(Number(v.value));else if(a.reference)out.push(0);else{const x=numeric(v);if(typeof x!=='number')return x;out.push(x);}continue;}
  if(!a.reference){const x=numeric(v);if(typeof x!=='number')return x;out.push(x);}
 }
 return out;
}
export function evaluateM48Range(name:string,args:readonly M47Input[],tick:Tick):M37Result{
 if(name==='IMSUM'||name==='IMPRODUCT')return complexCollection(name,args.flatMap(a=>list(a).filter(v=>v.kind!=='blank')),tick);
 if(paired.has(name)){
  const x=list(args[0]),y=list(args[1]);if(x.length!==y.length)return err('#N/A');
  const moments=new StablePairedMoments();let sum=0;
  for(let i=0;i<x.length;i++){tick();const a=x[i]!,b=y[i]!;if(a.kind==='error')return a;if(b.kind==='error')return b;if(a.kind!=='number'||b.kind!=='number')continue;
   if(name==='STEYX')moments.add(b.value,a.value);
   else sum+=name==='SUMXMY2'?(a.value-b.value)**2:name==='SUMX2MY2'?a.value*a.value-b.value*b.value:a.value*a.value+b.value*b.value;
  }
  if(name==='STEYX'){
   if(moments.count<3||moments.x.normalizedM2<=0)return err('#DIV/0!');
   const residuals=new StableSum(),slope=moments.normalizedSlope;
   for(let i=0;i<x.length;i++){tick();const a=x[i]!,b=y[i]!;if(a.kind==='number'&&b.kind==='number'){const r=moments.y.centered(a.value)-slope*moments.x.centered(b.value);residuals.add(r*r);}}
   return num(moments.y.restore(Math.sqrt(residuals.mean(moments.count-2))));
  }
  return num(sum);
 }
 if(name==='SERIESSUM'){
  const x=numeric(atom(args[0])),n=numeric(atom(args[1])),m=numeric(atom(args[2]));if(typeof x!=='number')return x;if(typeof n!=='number')return n;if(typeof m!=='number')return m;
  let sum=0;for(const [i,v]of list(args[3]).entries()){tick();if(v.kind==='blank')continue;if(v.kind==='error')return v;if(v.kind!=='number')return err('#VALUE!');sum+=v.value*x**(n+i*m);}
  return num(sum);
 }
 const values=gather(name==='TRIMMEAN'?args.slice(0,1):args,tick,aStats.has(name));if(!Array.isArray(values))return values;
 if(name==='MULTINOMIAL'){
  let total=0,out=1;for(const v of values){tick();if(v<0)return err('#NUM!');const n=Math.trunc(v);if(!Number.isSafeInteger(n+total))return err('#NUM!');
   // Sequential binomial product; use smaller side to bound work even
   // when a single argument is enormous.
   const k=Math.min(total,n);for(let i=1;i<=k;i++){tick();out*=((total+n-k+i)/i);if(!Number.isFinite(out))return err('#NUM!');}total+=n;}
  return num(Math.round(out));
 }
 if(name==='TRIMMEAN'){
  const p=numeric(atom(args[1]));if(typeof p!=='number')return p;if(p<0||p>=1)return err('#NUM!');if(!values.length)return err('#DIV/0!');
  values.sort((a,b)=>{tick();return a-b;});const drop=Math.floor(values.length*p/2),kept=values.slice(drop,values.length-drop);const sum=new StableSum();for(const v of kept){tick();sum.add(v);}return num(sum.mean(kept.length));
 }
 if(name==='MAXA'||name==='MINA'){if(!values.length)return num(0);let n=values[0]!;for(const x of values){tick();n=name==='MAXA'?Math.max(n,x):Math.min(n,x);}return num(n);}
 if(aStats.has(name)){const moments=new StableMoments();for(const x of values){tick();moments.add(x);}
  if(name==='AVERAGEA')return moments.count?num(moments.mean):err('#DIV/0!');const den=moments.count-Number(name==='VARA'||name==='STDEVA');return den<=0?err('#DIV/0!'):num(name.startsWith('STDEV')?moments.deviation(den):moments.variance(den));}
 return unsupported();
}
