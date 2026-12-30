// SPDX-License-Identifier: MIT
/** Original bounded scalar, collection and rectangular database kernels.
 * Numeric contracts follow documented Excel argument semantics; unverified
 * locale, date, and multiple-root profiles fail closed. */
import {StableMoments,StableSum} from './numerical-stability.js';
import type {CellValue} from '@office-ex/core';
import {M47_BY_NAME} from './m47-catalog.js';
import type {M37Input,M37Result} from './m37-evaluator.js';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Err=Extract<Scalar,{kind:'error'}>;
type Unsupported={kind:'unsupported'};
type Tick=()=>void;
type System='1900'|'1904';
export type M47Input=M37Input&{rows?:number;columns?:number};
const err=(value:Err['value']):Err=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
const str=(value:string):Scalar=>value.length<=32767?{kind:'string',value}:err('#VALUE!');
const unsupported=():Unsupported=>({kind:'unsupported'});
function numeric(v:Scalar|undefined,fallback=0):number|Err{
 if(v===undefined)return fallback;if(v.kind==='blank')return 0;
 if(v.kind==='number')return v.value;if(v.kind==='boolean')return Number(v.value);if(v.kind==='error')return v;
 if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(v.value.trim()))return err('#VALUE!');
 const n=Number(v.value);return Number.isFinite(n)?n:err('#NUM!');
}
function logical(v:Scalar|undefined,fallback=false):boolean|Err{
 if(v===undefined)return fallback;if(v.kind==='error')return v;if(v.kind==='blank')return false;if(v.kind==='number')return v.value!==0;if(v.kind==='boolean')return v.value;
 if(/^true$/i.test(v.value))return true;if(/^false$/i.test(v.value))return false;return err('#VALUE!');
}
const text=(v:Scalar|undefined)=>v===undefined||v.kind==='blank'?'':v.kind==='boolean'?v.value?'TRUE':'FALSE':String(v.value);
const mod=(v:number,n:number)=>((v%n)+n)%n;
const list=(v:M47Input|undefined):readonly Scalar[]=>!v?[]:'values'in v?v.values:v.value===undefined?[]:[v.value];
const atom=(v:M47Input|undefined)=>v&&'value'in v?v.value:undefined;
function gather(args:readonly M47Input[],tick:Tick):number[]|Err{
 const out:number[]=[];
 for(const a of args)for(const v of list(a)){tick();if(v.kind==='error')return v;if(v.kind==='number')out.push(v.value);else if(!a.reference&&v.kind!=='blank'){const n=numeric(v);if(typeof n!=='number')return n;out.push(n);}}
 return out;
}
// Q(1/2,x*x), evaluated with the convergent series for P near zero
// and a modified-Lentz continued fraction for Q in the tail.
function erfcPositive(x:number,tick:Tick):number{
 if(x===0)return 1;if(x>27.3)return 0;
 const z=x*x,base=Math.exp(-z+0.5*Math.log(z)-0.5*Math.log(Math.PI));
 if(z<1.5){let term=2,sum=term;for(let k=1;k<=200;k++){tick();term*=z/(k+0.5);sum+=term;if(Math.abs(term)<=Math.abs(sum)*1e-16)break;}return Math.max(0,1-base*sum);}
 let b=z+0.5,c=1e300,d=1/b,h=d;
 for(let k=1;k<=200;k++){tick();const a=-k*(k-0.5);b+=2;d=a*d+b;if(Math.abs(d)<1e-300)d=1e-300;c=b+a/c;if(Math.abs(c)<1e-300)c=1e-300;d=1/d;const delta=d*c;h*=delta;if(Math.abs(delta-1)<1e-15)break;}
 return base*h;
}
const erfc=(x:number,tick:Tick)=>x>=0?erfcPositive(x,tick):2-erfcPositive(-x,tick);
function erf(x:number,tick:Tick):number{
 if(Math.abs(x)>=0.75)return Math.sign(x)*(1-erfcPositive(Math.abs(x),tick));
 // Direct odd power series preserves relative accuracy near zero.
 const z=x*x;let term=x,sum=x;for(let k=1;k<=80;k++){tick();term*=-z/k;const add=term/(2*k+1);sum+=add;if(Math.abs(add)<=Math.abs(sum)*1e-16)break;}return 2*sum/Math.sqrt(Math.PI);
}
const cdf=(x:number,tick:Tick)=>0.5*erfc(-x/Math.SQRT2,tick);
function invNormal(p:number,tick:Tick):number{
 const tail=Math.min(p,1-p);let lo=0,hi=40;
 for(let i=0;i<80;i++){tick();const mid=(lo+hi)/2;if(0.5*erfcPositive(mid/Math.SQRT2,tick)>tail)lo=mid;else hi=mid;}
 return p===0.5?0:(p<0.5?-1:1)*(lo+hi)/2;
}
function date(v:Scalar|undefined,system:System):number|Err|Unsupported{
 if(v?.kind==='string')return unsupported();const n=numeric(v);if(typeof n!=='number')return n;
 const lo=system==='1904'?0:367,hi=system==='1904'?2957003:2958465;
 return n<0||n>=hi+1?err('#NUM!'):n<lo?unsupported():Math.floor(n);
}
const origin=(s:System)=>s==='1904'?Date.UTC(1904,0,1):Date.UTC(1899,11,30);
const datePart=(v:number,s:System)=>new Date(origin(s)+v*86400000);
function days360(a:Scalar|undefined,b:Scalar|undefined,method:Scalar|undefined,s:System):M37Result{
 const x=date(a,s),y=date(b,s),eu=logical(method);if(typeof x!=='number')return x;if(typeof y!=='number')return y;if(typeof eu!=='boolean')return eu;
 const start=datePart(x,s),end=datePart(y,s);
 const last=(d:Date)=>new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+1,0)).getUTCDate()===d.getUTCDate();
 let d1=start.getUTCDate(),d2=end.getUTCDate();
 if(eu){d1=Math.min(30,d1);d2=Math.min(30,d2);}
 else{if(last(start))d1=30;if(last(end))d2=d1>=30?30:31;}
 return num((end.getUTCFullYear()-start.getUTCFullYear())*360+(end.getUTCMonth()-start.getUTCMonth())*30+d2-d1);
}
// Root search in a monotonic signed-flow profile using the log-rate
// coordinate; reject unbracketed or nonfinite functions.
function rootRate(fn:(r:number)=>number,guess:number,tick:Tick):M37Result{
 if(!Number.isFinite(guess)||guess<=-1)return err('#NUM!');
 const mid=Math.log1p(guess);let a=mid,b=mid,fa=fn(Math.expm1(a)),fb=fa;
 if(!Number.isFinite(fa))return err('#NUM!');if(Math.abs(fa)<1e-12)return num(guess);
 for(let i=1;i<=40;i++){tick();a=Math.max(-20,mid-i*0.5);b=Math.min(20,mid+i*0.5);fa=fn(Math.expm1(a));fb=fn(Math.expm1(b));if(Number.isFinite(fa)&&Number.isFinite(fb)&&Math.sign(fa)!==Math.sign(fb))break;}
 if(!Number.isFinite(fa)||!Number.isFinite(fb)||Math.sign(fa)===Math.sign(fb))return err('#NUM!');
 for(let i=0;i<100;i++){tick();const m=(a+b)/2,r=Math.expm1(m),f=fn(r);if(!Number.isFinite(f))return err('#NUM!');if(Math.abs(f)<1e-12)return num(r);if(b-a<1e-14)return Math.abs(f)<1e-9?num(r):err('#NUM!');if(Math.sign(f)===Math.sign(fa)){a=m;fa=f;}else b=m;}
 return err('#NUM!');
}
function roundMultiple(a:number,b:number,up:boolean):Scalar{
 if(b===0)return num(0);const q=a/b,nearest=Math.round(q),v=Math.abs(q-nearest)<=Math.min(0.001,4*Number.EPSILON*Math.max(1,Math.abs(q)))?nearest:q;
 return num((up?Math.ceil(v):Math.floor(v))*b);
}
export function evaluateM47Scalar(name:string,args:readonly (Scalar|undefined)[],system:System,tick:Tick):M37Result{
 const e=args.find((v):v is Err=>v?.kind==='error');if(e)return e;
 if(name==='DAYS360')return days360(args[0],args[1],args[2],system);
 if(['CODE','UNICODE','CLEAN','PROPER'].includes(name)){
  const v=text(args[0]);if(name==='CLEAN')return str(v.replace(/[\x00-\x1f]/g,''));
  if(name==='PROPER'){let out='',word=false;for(const ch of v){tick();const letter=/\p{L}/u.test(ch);out+=letter?(word?ch.toLowerCase():ch.toUpperCase()):ch;word=letter;}return str(out);}
  const point=v.codePointAt(0);if(point===undefined)return err('#VALUE!');
  if(name==='CODE'&&point>127)return unsupported();return num(point);
 }
 if(name==='NORMDIST'||name==='NORM.DIST'||name==='NORM.S.DIST'){
  const standard=name==='NORM.S.DIST',x=numeric(args[0]),mean=standard?0:numeric(args[1]),sd=standard?1:numeric(args[2]),flag=logical(args[standard?1:3]);
  if(typeof x!=='number')return x;if(typeof mean!=='number')return mean;if(typeof sd!=='number')return sd;if(typeof flag!=='boolean')return flag;
  if(sd<=0)return err('#NUM!');const z=(x-mean)/sd;return num(flag?cdf(z,tick):Math.exp(-z*z/2)/(Math.sqrt(2*Math.PI)*sd));
 }
 const vals:number[]=[];for(const v of args){const n=numeric(v);if(typeof n!=='number')return n;vals.push(n);}
 const a=vals[0]??0,b=vals[1]??0,c=vals[2]??0,d=vals[3]??0;
 switch(name){
 case 'CHAR':case 'UNICHAR':{const n=Math.trunc(a),max=name==='CHAR'?255:0x10ffff;if(n<=0||n>max||n>=0xd800&&n<=0xdfff)return err('#VALUE!');if(name==='CHAR'&&n>127)return unsupported();return str(String.fromCodePoint(n));}
 case 'ACOSH':return a<1?err('#NUM!'):num(Math.acosh(a));
 case 'ASINH':return num(Math.asinh(a));
 case 'ATANH':return Math.abs(a)>=1?err('#NUM!'):num(Math.atanh(a));
 case 'ACOT':return num(Math.atan2(1,a));
 case 'ACOTH':return Math.abs(a)<=1?err('#NUM!'):num(Math.atanh(1/a));
 case 'COT':case 'SEC':case 'CSC':{if(Math.abs(a)>=2**27)return err('#NUM!');const den=name==='COT'?Math.tan(a):name==='SEC'?Math.cos(a):Math.sin(a);return den===0?err('#DIV/0!'):num(1/den);}
 case 'COTH':case 'CSCH':case 'SECH':{const den=name==='COTH'?Math.tanh(a):name==='CSCH'?Math.sinh(a):Math.cosh(a);return den===0?err('#DIV/0!'):num(1/den);}
 case 'SQRTPI':return a<0?err('#NUM!'):num(Math.sqrt(a*Math.PI));
 case 'FACTDOUBLE':{const n=Math.trunc(a);if(a<0||n>300)return err('#NUM!');let v=1;for(let i=n;i>1;i-=2){tick();v*=i;if(!Number.isFinite(v))return err('#NUM!');}return num(v);}
 case 'COMBINA':{const n=Math.trunc(a),k=Math.trunc(b);if(a<0||b<0||!Number.isSafeInteger(n+k)||n===0&&k>0)return err('#NUM!');if(k===0)return num(1);let v=1;const top=n+k-1,r=Math.min(k,n-1);for(let i=1;i<=r;i++){tick();v*=(top-r+i)/i;if(!Number.isFinite(v))return err('#NUM!');}return num(Math.round(v));}
 case 'MROUND':{if(a!==0&&b!==0&&Math.sign(a)!==Math.sign(b))return err('#NUM!');if(!b)return num(0);const q=Math.abs(a/b);return num(Math.sign(a)*Math.floor(q+0.5)*Math.abs(b));}
 case 'EVEN':return num(Math.sign(a)*Math.ceil(Math.abs(a)/2)*2);
 case 'ODD':return num((a<0?-1:1)*Math.max(1,Math.ceil((Math.abs(a)-1)/2)*2+1));
 case 'CEILING':case 'FLOOR':{if(a>0&&b<0)return err('#NUM!');if(name==='FLOOR'&&b===0)return err('#DIV/0!');return roundMultiple(a,Math.abs(b),name==='CEILING'?(b>=0):(b<0));}
 case 'CEILING.MATH':case 'FLOOR.MATH':case 'CEILING.PRECISE':case 'FLOOR.PRECISE':case 'ISO.CEILING':{const step=Math.abs(args[1]===undefined?1:b),up=name.startsWith('CEILING')||name==='ISO.CEILING';return roundMultiple(a,step,a<0&&name.endsWith('.MATH')&&c!==0?!up:up);}
 case 'DELTA':return num(a===b?1:0);
 case 'GESTEP':return num(a>=b?1:0);
 case 'ERF':return num(args[1]===undefined?erf(a,tick):erf(b,tick)-erf(a,tick));
 case 'ERF.PRECISE':return num(erf(a,tick));
 case 'ERFC':case 'ERFC.PRECISE':return num(erfc(a,tick));
 case 'STANDARDIZE':return c<=0?err('#NUM!'):num((a-b)/c);
 case 'NORMSDIST':return num(cdf(a,tick));
 case 'NORMINV':case 'NORM.INV':case 'NORMSINV':case 'NORM.S.INV':{const standard=name==='NORMSINV'||name==='NORM.S.INV',sd=standard?1:c;if(a<=0||a>=1||sd<=0)return err('#NUM!');return num((standard?0:b)+sd*invNormal(a,tick));}
 case 'RRI':return a<=0||b<=0||c<0?err('#NUM!'):num(Math.expm1(Math.log(c/b)/a));
 case 'PDURATION':return a<=0||b<=0||c<=0?err('#NUM!'):num(Math.log(c/b)/Math.log1p(a));
 case 'ISPMT':return c===0?err('#DIV/0!'):c<0||b<0||b>=c?err('#NUM!'):num(-a*d*(1-b/c));
 case 'DB':case 'DDB':{
  const extra=args[4]===undefined?(name==='DB'?12:2):vals[4]!;if(a<0||b<0||c<=0||d<1||extra<=0||name==='DB'&&(extra>12||!Number.isInteger(extra)))return err('#NUM!');
  if(!Number.isInteger(c)||!Number.isInteger(d)||c>10000)return unsupported();if(d>c+(name==='DB'&&extra<12?1:0))return err('#NUM!');
  if(b>=a||!a)return num(0);
  const rate=name==='DB'?Math.round((1-(b/a)**(1/c))*1000)/1000:extra/c;
  let book=a,dep=0;
  for(let i=1;i<=d;i++){tick();dep=name==='DB'?(i===1?a*rate*extra/12:i===c+1?book*rate*(12-extra)/12:book*rate):Math.min(book*rate,Math.max(0,book-b));book-=dep;}
  return num(dep);
 }
 case 'RATE':{
  const fv=d,type=vals[4]??0,guess=args[5]===undefined?0.1:vals[5]!;if(a<=0||!Number.isInteger(type)||![0,1].includes(type))return err('#NUM!');
  // Future-value discounted balance. Only conventional cash-flow signs
  // admitted, avoiding ambiguous multi-root and pathological guesses.
  const signs=[c,b,fv].filter(x=>x!==0).map(Math.sign);if(signs.length<2||signs.slice(1).some(x=>x===signs[0]))return unsupported();
  const scale=Math.max(Math.abs(c),Math.abs(b),Math.abs(fv),1);
  return rootRate(r=>{const l=-a*Math.log1p(r),discount=Math.exp(l),ann=r===0?a:-Math.expm1(l)/r;return c/scale+b/scale*ann*(1+r*type)+fv/scale*discount;},guess,tick);
 }
 default:return unsupported();
 }
}
const database=(name:string)=>M47_BY_NAME.get(name)?.category==='database';
export function m47Collection(name:string,index:number):boolean{
 if(database(name))return index!==1;
 if(name==='CONCAT')return true;if(name==='TEXTJOIN')return index>=2;
 if(['GEOMEAN','HARMEAN','SKEW','SKEW.P','KURT','MODE','MODE.SNGL'].includes(name))return true;
 if(name==='FVSCHEDULE')return index===1;if(name==='MIRR')return index===0;
 if(name==='XNPV')return index>=1;if(name==='XIRR')return index<2;
 return (name==='WORKDAY.INTL'||name==='NETWORKDAYS.INTL')&&index===3;
}
export function m47Dense(name:string,index:number):boolean{return database(name)&&index!==1||name==='TEXTJOIN'&&index>=2||name==='CONCAT'||name==='XNPV'&&index>=1||name==='XIRR'&&index<2;}
export type CompileDatabaseCriterion=(value:Scalar)=>((v:Scalar)=>boolean)|undefined;
function moments(values:readonly number[],tick:Tick){let mean=0,n=0;for(const v of values){tick();mean+=(v-mean)/++n;}let m2=0,m3=0,m4=0;for(const v of values){tick();const d=v-mean,q=d*d;m2+=q;m3+=q*d;m4+=q*q;}return {n,mean,m2,m3,m4};}
function evaluateDatabase(name:string,args:readonly M47Input[],compile:CompileDatabaseCriterion,tick:Tick):M37Result{
 const [db,field,criteria]=args,ds=db?.rows,dc=db?.columns,cs=criteria?.rows,cc=criteria?.columns;
 if(!ds||!dc||!cs||!cc||ds<2||cs<2||!db||!criteria)return err('#VALUE!');
 const data=list(db),tests=list(criteria),f=atom(field),headers=data.slice(0,dc),labels=headers.map(v=>v.kind==='string'?v.value.toUpperCase():'');
 if(labels.some(v=>!v)||new Set(labels).size!==labels.length)return unsupported();
 const allFields=f===undefined&&(name==='DCOUNT'||name==='DCOUNTA');
 const fieldIndex=allFields?0:f?.kind==='string'?labels.indexOf(f.value.toUpperCase()):f?.kind==='number'&&Number.isInteger(f.value)?f.value-1:-1;
 if(f?.kind==='error')return f;
 if(fieldIndex<0||fieldIndex>=dc)return err('#VALUE!');
 const keys=tests.slice(0,cc).map(v=>v.kind==='string'?labels.indexOf(v.value.toUpperCase()):-1);
 // Formula criteria / unknown field headings are not approximated.
 if(keys.some(v=>v<0))return unsupported();
 const clauses:({col:number;match:(v:Scalar)=>boolean}[])[]=[];
 for(let r=1;r<cs;r++){const row:typeof clauses[number]=[];for(let c=0;c<cc;c++){tick();let value=tests[r*cc+c]!;if(value.kind==='blank'||value.kind==='string'&&!value.value)continue;if(value.kind==='error')return value;
  if(value.kind==='string'&&!/^(?:<=|>=|<>|=|<|>)/.test(value.value)&&!/[*?~]/.test(value.value)&&!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value.value.trim())&&!/^(TRUE|FALSE)$/i.test(value.value))value={kind:'string',value:value.value+'*'};
  const match=compile(value);if(!match)return unsupported();row.push({col:keys[c]!,match});}clauses.push(row);}
 const selected:Scalar[]=[];
 for(let r=1;r<ds;r++){tick();if(clauses.some(clause=>clause.every(({col,match})=>{tick();return match(data[r*dc+col]!);})))selected.push(allFields?num(1):data[r*dc+fieldIndex]!);}
 if(name==='DGET')return selected.length===0?err('#VALUE!'):selected.length>1?err('#NUM!'):selected[0]!.kind==='blank'?num(0):selected[0]!;
 if(name==='DCOUNTA')return num(selected.filter(v=>v.kind!=='blank').length);
 if(name==='DCOUNT')return num(selected.filter(v=>v.kind==='number').length);
 const failure=selected.find((v):v is Err=>v.kind==='error');if(failure)return failure;
 const values=selected.filter((v):v is Extract<Scalar,{kind:'number'}>=>v.kind==='number').map(v=>v.value);
 if(name==='DSUM'){const sum=new StableSum();for(const x of values){tick();sum.add(x);}return num(sum.value);}
 if(name==='DPRODUCT')return num(values.length?values.reduce((a,b)=>a*b,1):0);
 if(name==='DMIN'||name==='DMAX')return num(values.length?(name==='DMIN'?Math.min(...values):Math.max(...values)):0);
 const m=new StableMoments();for(const x of values){tick();m.add(x);}if(name==='DAVERAGE')return m.count?num(m.mean):err('#DIV/0!');
 const sample=name==='DVAR'||name==='DSTDEV',den=m.count-Number(sample);if(den<=0)return err('#DIV/0!');
 return num(name.startsWith('DSTDEV')?m.deviation(den):m.variance(den));
}
function customCalendar(name:string,args:readonly M47Input[],system:System,tick:Tick):M37Result{
 const start=date(atom(args[0]),system),second=name==='NETWORKDAYS.INTL'?date(atom(args[1]),system):numeric(atom(args[1]));if(typeof start!=='number')return start;if(typeof second!=='number')return second;
 const w=atom(args[2]);let mask:string;
 if(w?.kind==='string'){mask=w.value;if(!/^[01]{7}$/.test(mask))return err('#VALUE!');}
 else{const n=numeric(w,1);if(typeof n!=='number')return n;if(!Number.isInteger(n)||!((n>=1&&n<=7)||(n>=11&&n<=17)))return err('#NUM!');
  const first=n<=7?mod(n+4,7):mod(n-12,7),days=Array(7).fill('0');days[first]='1';if(n<=7)days[(first+1)%7]='1';mask=days.join('');}
 const work=(v:number)=>mask[mod(v+(system==='1904'?4:5),7)]==='0';
 const hol=new Set<number>();for(const v of list(args[3])){tick();if(v.kind==='blank')continue;const n=date(v,system);if(typeof n!=='number')return n;hol.add(n);}
 const count=(a:number,b:number)=>{if(a>b)return 0;const len=b-a+1;let n=Math.floor(len/7)*[...mask].filter(v=>v==='0').length;for(let i=0;i<len%7;i++){tick();if(work(a+i))n++;}for(const h of hol){tick();if(h>=a&&h<=b&&work(h))n--;}return n;};
 if(name==='NETWORKDAYS.INTL')return num(second>=start?count(start,second):-count(second,start));
 if(mask==='1111111')return err('#VALUE!');
 const days=Math.trunc(second),min=system==='1904'?0:367,max=system==='1904'?2957003:2958465;
 if(!days)return num(start);const target=Math.abs(days);let lo=days>0?start+1:min,hi=days>0?max:start-1;
 if(count(lo,hi)<target)return err('#NUM!');
 while(lo<hi){tick();const mid=days>0?Math.floor((lo+hi)/2):Math.ceil((lo+hi)/2);if(days>0){if(count(start+1,mid)>=target)hi=mid;else lo=mid+1;}else if(count(mid,start-1)>=target)lo=mid;else hi=mid-1;}
 return num(lo);
}
export function evaluateM47Range(name:string,args:readonly M47Input[],system:System,tick:Tick,compile:CompileDatabaseCriterion):M37Result{
 if(database(name))return evaluateDatabase(name,args,compile,tick);
 if(name==='WORKDAY.INTL'||name==='NETWORKDAYS.INTL')return customCalendar(name,args,system,tick);
 if(name==='CONCAT'||name==='TEXTJOIN'){
  const join=name==='TEXTJOIN',delimiter=join?atom(args[0]):undefined,ignore=join?logical(atom(args[1])):false;if(delimiter?.kind==='error')return delimiter;if(typeof ignore!=='boolean')return ignore;
  const sep=text(delimiter);let result='',first=true;for(const arg of args.slice(join?2:0))for(const v of list(arg)){tick();if(v.kind==='error')return v;const t=text(v);if(ignore&&!t)continue;result+=(first?'':sep)+t;first=false;if(result.length>32767)return err('#VALUE!');}return str(result);
 }
 if(name==='FVSCHEDULE'){let principal=numeric(atom(args[0]));if(typeof principal!=='number')return principal;for(const v of list(args[1])){tick();if(v.kind==='blank')continue;if(v.kind==='error')return v;if(v.kind!=='number')return err('#VALUE!');principal*=1+v.value;}return num(principal);}
 if(name==='MIRR'){
  const v=gather(args.slice(0,1),tick),a=numeric(atom(args[1])),b=numeric(atom(args[2]));if(!Array.isArray(v))return v;if(typeof a!=='number')return a;if(typeof b!=='number')return b;
  if(a<=-1||b<=-1)return err('#NUM!');if(v.length<2||!v.some(x=>x>0)||!v.some(x=>x<0))return err('#DIV/0!');
  let pv=0,fv=0;for(let i=0;i<v.length;i++){tick();const x=v[i]!;if(x<0)pv+=x/(1+a)**i;else fv+=x*(1+b)**(v.length-1-i);}
  return num(Math.expm1(Math.log(-fv/pv)/(v.length-1)));
 }
 if(name==='XNPV'||name==='XIRR'){
  const offset=name==='XNPV'?1:0,vs=list(args[offset]),ds=list(args[offset+1]);if(vs.length!==ds.length||!vs.length)return err('#NUM!');
  const flows:number[]=[],days:number[]=[];
  for(let i=0;i<vs.length;i++){tick();const v=vs[i]!;if(v.kind==='error')return v;if(v.kind!=='number')return unsupported();const t=date(ds[i],system);if(typeof t!=='number')return t;flows.push(v.value);days.push(t);}
  if(days.some(t=>t<days[0]!))return err('#NUM!');const rate=numeric(atom(args[name==='XNPV'?0:2]),0.1);if(typeof rate!=='number')return rate;if(rate<=-1)return err('#NUM!');
  const scale=Math.max(1,...flows.map(Math.abs)),fn=(r:number)=>{let value=0;for(let i=0;i<flows.length;i++){tick();value+=flows[i]!/scale*Math.exp(-(days[i]!-days[0]!)/365*Math.log1p(r));}return value;};
  if(name==='XNPV')return num(fn(rate)*scale);
  if(!flows.some(x=>x<0)||!flows.some(x=>x>0))return err('#NUM!');
  // Reject ambiguous schedules rather than claiming the Excel guess root.
  if(!flows[0]||flows.slice(1).some(x=>x!==0&&Math.sign(x)===Math.sign(flows[0]!))||days.slice(1).every(t=>t===days[0]))return unsupported();
  return rootRate(fn,rate,tick);
 }
 const values=gather(args,tick);if(!Array.isArray(values))return values;
 if(name==='MODE'||name==='MODE.SNGL'){const freq=new Map<number,number>();let best=1,selected:number|undefined;for(const v of values){tick();const n=(freq.get(v)??0)+1;freq.set(v,n);if(n>best){best=n;selected=v;}}if(selected===undefined)return err('#N/A');return num(values.find(v=>freq.get(v)===best)!);}
 if(name==='GEOMEAN'||name==='HARMEAN'){if(!values.length)return err('#DIV/0!');let sum=0;for(const v of values){tick();if(v<=0)return err('#NUM!');sum+=name==='GEOMEAN'?Math.log(v):1/v;}return num(name==='GEOMEAN'?Math.exp(sum/values.length):values.length/sum);}
 const m=moments(values,tick),{n,m2,m3,m4}=m;if(n<(name==='KURT'?4:name==='SKEW'?3:2)||m2<=0)return err('#DIV/0!');
 if(name==='SKEW.P')return num(Math.sqrt(n)*m3/m2**1.5);
 const sd=Math.sqrt(m2/(n-1));if(name==='SKEW')return num(n*m3/((n-1)*(n-2)*sd**3));
 if(name==='KURT')return num(n*(n+1)*m4/((n-1)*(n-2)*(n-3)*sd**4)-3*(n-1)**2/((n-2)*(n-3)));
 return unsupported();
}
