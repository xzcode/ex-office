// SPDX-License-Identifier: MIT
import type {CellValue} from '@office-ex/core';
type Scalar=Exclude<CellValue,{kind:'formula'}>;
type Err=Extract<Scalar,{kind:'error'}>;
type Result=Scalar|{kind:'unsupported'};
const err=(value:Err['value']):Err=>({kind:'error',value});
const num=(value:number):Scalar=>Number.isFinite(value)?{kind:'number',value:value===0?0:value}:err('#NUM!');
type Complex={r:number;i:number;s:'i'|'j';explicit:boolean};
const pair=(r:number,i:number,s:'i'|'j'='i',explicit=false):Complex=>({r,i,s,explicit});
const literal=(n:number)=>Number(n.toPrecision(15)).toString();
function complexText(z:Complex):Result{
 if(!Number.isFinite(z.r)||!Number.isFinite(z.i))return err('#NUM!');
 const r=z.r===0?'':literal(z.r),i=z.i===0?'':(z.i===1?'':z.i===-1?'-':literal(z.i))+z.s;
 return {kind:'string',value:r&&i?r+(z.i>0?'+':'')+i:r||i||'0'};
}
function parse(v:Scalar|undefined):Complex|Err{
 if(!v||v.kind==='blank')return pair(0,0);
 if(v.kind==='error')return v;
 if(v.kind==='number')return pair(v.value,0);
 if(v.kind!=='string')return err('#VALUE!');
 const t=v.value.trim(),s=t.endsWith('j')?'j':'i',explicit=t.endsWith('i')||t.endsWith('j');
 const numeric='[+-]?(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?';
 const valid=new RegExp('^'+numeric+'$');
 if(!explicit){return valid.test(t)&&Number.isFinite(Number(t))?pair(Number(t),0):err('#NUM!');}
 const body=t.slice(0,-1);
 const matches=new RegExp('^('+numeric+')([+-](?:(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?)?)$').exec(body);
 let r=0,i=0;
 if(matches){r=Number(matches[1]);i=matches[2]==='+'?1:matches[2]==='-'?-1:Number(matches[2]);}
 else if(body===''||body==='+'||body==='-')i=body==='-'?-1:1;
 else if(valid.test(body))i=Number(body);else return err('#NUM!');
 return Number.isFinite(r)&&Number.isFinite(i)?pair(r,i,s,true):err('#NUM!');
}
function suffix(a:Complex,b:Complex):'i'|'j'|Err{
 if(a.explicit&&b.explicit&&a.s!==b.s)return err('#VALUE!');return a.explicit?a.s:b.s;
}
function mul(a:Complex,b:Complex,s:'i'|'j'):Complex{return pair(a.r*b.r-a.i*b.i,a.r*b.i+a.i*b.r,s,a.explicit||b.explicit);}
function div(a:Complex,b:Complex,s:'i'|'j'):Complex|Err{
 if(b.r===0&&b.i===0)return err('#NUM!');
 const scale=Math.max(Math.abs(b.r),Math.abs(b.i)),br=b.r/scale,bi=b.i/scale,den=br*br+bi*bi;
 return pair((a.r/scale*br+a.i/scale*bi)/den,(a.i/scale*br-a.r/scale*bi)/den,s,a.explicit||b.explicit);
}
function polar(m:number,t:number,s:'i'|'j',explicit:boolean):Complex{
 const r=m*Math.cos(t),i=m*Math.sin(t);
 // Suppress only trigonometric roundoff at an exact axis, not small
 // nonzero complex inputs (which retain their full scale).
 const eps=4*Number.EPSILON*Math.abs(m);return pair(Math.abs(r)<=eps?0:r,Math.abs(i)<=eps?0:i,s,explicit);
}
export function complexScalar(name:string,args:readonly (Scalar|undefined)[],numeric:(v:Scalar|undefined)=>number|Err):Result{
 if(name==='COMPLEX'){
  const r=numeric(args[0]),i=numeric(args[1]);if(typeof r!=='number')return r;if(typeof i!=='number')return i;
  const v=args[2],s=v===undefined?'i':v.kind==='string'?v.value:'';
  if(s!=='i'&&s!=='j')return err('#VALUE!');return complexText(pair(r,i,s,true));
 }
 const a=parse(args[0]);if('kind'in a)return a;const r=a.r,i=a.i,s=a.s;
 if(name==='IMREAL')return num(r);if(name==='IMAGINARY')return num(i);if(name==='IMABS')return num(Math.hypot(r,i));
 if(name==='IMARGUMENT')return r===0&&i===0?err('#DIV/0!'):num(Math.atan2(i,r));
 if(name==='IMCONJUGATE')return complexText(pair(r,-i,s,a.explicit));
 if(name==='IMSUB'||name==='IMDIV'){
  const b=parse(args[1]);if('kind'in b)return b;const u=suffix(a,b);if(typeof u!=='string')return u;
  if(name==='IMSUB')return complexText(pair(r-b.r,i-b.i,u,a.explicit||b.explicit));
  const q=div(a,b,u);return 'kind'in q?q:complexText(q);
 }
 if(name==='IMLN'||name==='IMLOG10'||name==='IMLOG2'){
  if(!r&&!i)return err('#NUM!');const scale=name==='IMLOG10'?Math.LN10:name==='IMLOG2'?Math.LN2:1;
  return complexText(pair(Math.log(Math.hypot(r,i))/scale,Math.atan2(i,r)/scale,s,a.explicit));
 }
 if(name==='IMEXP')return complexText(polar(Math.exp(r),i,s,a.explicit));
 if(name==='IMSQRT'||name==='IMPOWER'){
  const p=name==='IMSQRT'?0.5:numeric(args[1]);if(typeof p!=='number')return p;
  const m=Math.hypot(r,i);if(!m&&p<0)return err('#NUM!');
  return complexText(polar(m**p,Math.atan2(i,r)*p,s,a.explicit));
 }
 const sin=()=>pair(Math.sin(r)*Math.cosh(i),Math.cos(r)*Math.sinh(i),s,a.explicit);
 const cos=()=>pair(Math.cos(r)*Math.cosh(i),-Math.sin(r)*Math.sinh(i),s,a.explicit);
 if(name==='IMSIN')return complexText(sin());if(name==='IMCOS')return complexText(cos());
 if(name==='IMSINH')return complexText(pair(Math.sinh(r)*Math.cos(i),Math.cosh(r)*Math.sin(i),s,a.explicit));
 if(name==='IMCOSH')return complexText(pair(Math.cosh(r)*Math.cos(i),Math.sinh(r)*Math.sin(i),s,a.explicit));
 if(name==='IMTAN'){const q=div(sin(),cos(),s);return 'kind'in q?q:complexText(q);}
 return {kind:'unsupported'};
}
export function complexCollection(name:string,values:readonly Scalar[],tick:()=>void):Result{
 let out=pair(name==='IMSUM'?0:1,0);
 for(const v of values){tick();const z=parse(v);if('kind'in z)return z;const s=suffix(out,z);if(typeof s!=='string')return s;
  out=name==='IMSUM'?pair(out.r+z.r,out.i+z.i,s,out.explicit||z.explicit):mul(out,z,s);
 }
 return complexText(out);
}
type Unit={dimension:string;factor:number;prefix?:boolean;offset?:number;power?:number};
const units=new Map<string,Unit>();
function group(dimension:string,items:Record<string,number>,prefixes:readonly string[]=[],power=1){
 for(const [k,factor]of Object.entries(items))units.set(k,{dimension,factor,prefix:prefixes.includes(k),power});
}
group('mass',{g:.001,sg:14.5939029372064,lbm:.45359237,ozm:.028349523125,grain:.00006479891,stone:6.35029318,ton:907.18474,uk_ton:1016.0469088,LTON:1016.0469088,cwt:45.359237,shweight:45.359237,uk_cwt:50.80234544,lcwt:50.80234544},['g']);
group('length',{m:1,mi:1609.344,Nmi:1852,in:.0254,ft:.3048,yd:.9144,ang:1e-10,ly:9460730472580800,parsec:3.0856775814913673e16,pc:3.0856775814913673e16,Picapt:.0254/72,Pica:.0254/72},['m','ang','pc','parsec','ly']);
group('time',{yr:31557600,day:86400,d:86400,hr:3600,mn:60,min:60,sec:1,s:1},['sec','s']);
group('pressure',{Pa:1,p:1,atm:101325,at:101325,mmHg:133.322387415,psi:6894.757293168,Torr:101325/760},['Pa','p','atm','at','mmHg','Torr']);
group('force',{N:1,dyn:1e-5,dy:1e-5,lbf:4.4482216152605,pond:.00980665},['N','dyn','dy','pond']);
group('energy',{J:1,e:1e-7,c:4.184,cal:4.1868,Wh:3600,wh:3600,eV:1.602176634e-19,ev:1.602176634e-19,flb:1.3558179483314,BTU:1055.05585262,btu:1055.05585262,HPh:2684519.537696},['J','e','c','cal','Wh','wh','eV','ev']);
group('power',{W:1,w:1,HP:745.69987158227,h:745.69987158227,PS:735.49875},['W','w']);
group('magnetism',{T:1,ga:1e-4},['T','ga']);
group('volume',{l:.001,L:.001,lt:.001,tsp:.00000492892159375,tbs:.00001478676478125,oz:.0000295735295625,cup:.0002365882365,pt:.000473176473,us_pt:.000473176473,uk_pt:.00056826125,qt:.000946352946,gal:.003785411784,uk_gal:.00454609,uk_qt:.0011365225},['l','L','lt']);
group('speed',{'m/s':1,'m/sec':1,'m/hr':1/3600,kn:1852/3600,mph:1609.344/3600},['m/s','m/sec','m/hr']);
group('data',{bit:1,byte:8},['bit','byte']);
for(const [base,f]of Object.entries({m:1,in:.0254,ft:.3048,yd:.9144,mi:1609.344,Nmi:1852})){
 group('area',{[base+'2']:f**2,[base+'^2']:f**2},base==='m'?[base+'2',base+'^2']:[],2);
 group('volume',{[base+'3']:f**3,[base+'^3']:f**3},base==='m'?[base+'3',base+'^3']:[],3);
}
group('area',{ha:10000,acre:4046.8564224,us_acre:4046.872609874252});
for(const [k,f,o]of [['C',1,273.15],['cel',1,273.15],['K',1,0],['kel',1,0],['F',5/9,459.67*5/9],['fah',5/9,459.67*5/9],['Rank',5/9,0],['Reau',1.25,273.15]] as const)units.set(k,{dimension:'temperature',factor:f,offset:o});
const metric:readonly [string,number][]=[['da',10],['Y',1e24],['Z',1e21],['E',1e18],['P',1e15],['T',1e12],['G',1e9],['M',1e6],['k',1e3],['h',1e2],['e',10],['d',.1],['c',.01],['m',.001],['u',1e-6],['n',1e-9],['p',1e-12],['f',1e-15],['a',1e-18],['z',1e-21],['y',1e-24]];
const binary:readonly [string,number][]=[['Ki',2**10],['Mi',2**20],['Gi',2**30],['Ti',2**40],['Pi',2**50],['Ei',2**60],['Zi',2**70],['Yi',2**80]];
function unit(name:string):Unit|undefined{
 const direct=units.get(name);if(direct)return direct;
 for(const [p,f]of [...binary,...metric])if(name.startsWith(p)){
  const base=units.get(name.slice(p.length));if(!base?.prefix||p.endsWith('i')&&base.dimension!=='data')continue;
  return {...base,factor:base.factor*f**(base.power??1)};
 }
}
export function convertUnit(value:number,from:string,to:string):Result{
 const a=unit(from),b=unit(to);
 // Unknown units are not silently mapped to approximate physical quantities.
 if(!a||!b)return {kind:'unsupported'};
 if(a.dimension!==b.dimension)return err('#N/A');
 return num(((value*a.factor+(a.offset??0))-(b.offset??0))/b.factor);
}
