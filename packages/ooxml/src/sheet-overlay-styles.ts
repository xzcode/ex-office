// SPDX-License-Identifier: MIT
/** Append-only copy-on-write style updates. Existing component/index identities
 * and unfamiliar properties survive; only explicitly changed supported
 * properties in the selected cell's cloned style are written. */
import type {Document,Element} from '@xmldom/xmldom';
import {OfficeError} from '@office-ex/contracts';
import type {Cell,CellStyle,Color,SheetsDocument,DeepReadonly} from '@office-ex/core';
import type {OpcPackage} from './opc.js';
import {childElements,parseXml,serializeXml} from './xml.js';
import {overlayBuiltInNumberFormat,overlayCellBorderXml,overlaySourceBorderSupported,readRecoverySheetFormatting} from './sheets-xlsx.js';
import type {ContainerOptions} from './limits.js';
const S='http://schemas.openxmlformats.org/spreadsheetml/2006/main',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XMLNS='http://www.w3.org/2000/xmlns/';
const keys=['fontFamily','fontSize','bold','italic','underline','color'] as const;
const alignmentKeys=['alignment','verticalAlignment','wrapText'] as const;
const borderKeys=['border','borderEdges','diagonalBorder'] as const;
function need(x:unknown,m:string):asserts x{if(!x)throw new OfficeError('unsupported','Source-format style: '+m);}
const canonical=(x:unknown):string=>x===undefined?'undefined':x===null||typeof x!=='object'?JSON.stringify(x):Array.isArray(x)?'['+x.map(canonical).join(',')+']':'{'+Object.entries(x).filter(([,v])=>v!==undefined).sort(([a],[b])=>a.localeCompare(b)).map(([k,v])=>JSON.stringify(k)+':'+canonical(v)).join(',')+'}';
const same=(a:unknown,b:unknown)=>canonical(a)===canonical(b);
function one(e:Element|undefined,name:string){const a=e?childElements(e).filter(x=>x.namespaceURI===S&&x.localName===name):[];need(a.length<=1,'Ambiguous '+name);return a[0];}
const attr=(e:Element|undefined,k:string)=>e?.hasAttribute(k)?e.getAttribute(k)??undefined:undefined;
function clone(e:Element){return e.cloneNode(true) as Element;}
function index(v:string|undefined,count:number){need(v===undefined||/^\d+$/.test(v),'Invalid source style index');const n=Number(v??'0');need(Number.isSafeInteger(n)&&n>=0&&n<count,'Invalid source style reference');return n;}
function color(c:DeepReadonly<Color>):string{need(c.kind==='rgba'&&c.alpha===255,'Only opaque RGB source style changes supported');return 'FF'+[c.red,c.green,c.blue].map(n=>n.toString(16).padStart(2,'0')).join('').toUpperCase();}
type StyleCell=Pick<Cell,'style'|'numberFormat'>|undefined;
function effectiveFont(base:DeepReadonly<SheetsDocument>,cell:DeepReadonly<StyleCell>){
 const s=cell?.style??{};return Object.fromEntries(keys.map(k=>[k,s[k]??base.defaultTextStyle[k]]));
}
export function normalizeOverlayCellStyle(base:DeepReadonly<SheetsDocument>,cell:DeepReadonly<Cell>|undefined){
 if(!cell)return {};
 const {value,style,numberFormat,...rest}=cell;
 const normalized:Record<string,unknown>={...style};
 for(const k of keys)if(same(normalized[k],base.defaultTextStyle[k])||(normalized[k]===false&&base.defaultTextStyle[k]===undefined))delete normalized[k];
 return {...rest,...(Object.keys(normalized).length?{style:normalized}:{}),...(numberFormat&&numberFormat!=='General'?{numberFormat}:{})};
}
export class SheetOverlayStyles{
 readonly path:string;readonly doc:Document;readonly top:Element;
 readonly defaultStyle:DeepReadonly<StyleCell>;
 private changed=false;private cache=new Map<string,number>();private components=new Map<string,number>();
 constructor(private pkg:OpcPackage,private base:SheetsDocument,private options:ContainerOptions){
  const rels=(pkg.relationships.get(pkg.mainPart!)??[]).filter(r=>r.type===R+'/styles');need(rels.length===1&&rels[0]!.targetPart,'Source has no unique styles part');
  this.path=rels[0]!.targetPart!;this.doc=parseXml(pkg.parts.get(this.path)!,options);this.top=this.doc.documentElement!;need(this.top.namespaceURI===S&&this.top.localName==='styleSheet','Invalid style root');
  this.defaultStyle=readRecoverySheetFormatting(pkg,options,()=>{}).styles[0];
 }
 private table(name:string,item:string){const e=one(this.top,name);need(e,'Missing '+name);const children=childElements(e);need(children.every(c=>c.namespaceURI===S&&c.localName===item)&&children.length<64000,'Unsupported '+name+' table');return {element:e,children};}
 private append(name:string,item:string,node:Element,key:string):number{
  const cacheKey=name+':'+key,old=this.components.get(cacheKey);if(old!==undefined)return old;
  const t=this.table(name,item),i=t.children.length;t.element.appendChild(node);t.element.setAttribute('count',String(i+1));this.components.set(cacheKey,i);this.changed=true;return i;
 }
 private child(name:string,attrs:Record<string,string>={}):Element{const e=this.doc.createElementNS(S,name);for(const [k,v]of Object.entries(attrs))e.setAttribute(k,v);return e;}
 private remove(e:Element,key:string){const p=one(e,key);if(p)e.removeChild(p);}
 private set(e:Element,key:string,attrs:Record<string,string>|undefined){
  const old=one(e,key);if(!attrs){if(old)e.removeChild(old);return;}
  const p=this.child(key,attrs);if(old)e.replaceChild(p,old);else e.appendChild(p);
 }
 private formatId(code:string):number{
  const builtIn=overlayBuiltInNumberFormat(code);if(builtIn!==undefined)return builtIn;
  need(code.length>0&&code.length<=1024&&!/[\x00-\x1f]/.test(code),'Invalid number format');
  let e=one(this.top,'numFmts');if(!e){e=this.child('numFmts');this.top.insertBefore(e,one(this.top,'fonts')??this.top.firstChild);}
  const entries=childElements(e),used=new Set<number>();need(entries.length<64000&&entries.every(n=>n.namespaceURI===S&&n.localName==='numFmt'),'Invalid number format table');
  for(const n of entries){const id=Number(attr(n,'numFmtId'));need(Number.isSafeInteger(id)&&id>=164&&id<=65535&&!used.has(id),'Invalid custom format ID');if(attr(n,'formatCode')===code)return id;used.add(id);}
  let id=164;while(used.has(id))id++;need(id<=65535,'Number format ID budget');e.appendChild(this.child('numFmt',{numFmtId:String(id),formatCode:code}));e.setAttribute('count',String(entries.length+1));this.changed=true;return id;
 }
 update(cell:Element,before:DeepReadonly<StyleCell>,after:DeepReadonly<StyleCell>):void{
  const table=this.table('cellXfs','xf'),id=index(attr(cell,'s'),table.children.length),source=table.children[id]!;
  const oldFont=effectiveFont(this.base,before),newFont=effectiveFont(this.base,after),a=before?.style??{},b=after?.style??{};
  const changes={font:keys.filter(k=>!same(oldFont[k],newFont[k])),alignment:alignmentKeys.filter(k=>!same(a[k],b[k])),border:borderKeys.some(k=>!same(a[k],b[k])),fill:!same(a.fill,b.fill),format:(before?.numberFormat??'General')!==(after?.numberFormat??'General')};
  if(!changes.font.length&&!changes.alignment.length&&!changes.border&&!changes.fill&&!changes.format)return;
  const key=canonical([id,changes,newFont,b,after?.numberFormat??'General']),cached=this.cache.get(key);if(cached!==undefined){cell.setAttribute('s',String(cached));return;}
  // Cloning an XF preserves unrelated alignment, protection, and future
  // properties; locked/protected application flags are not bypassed.
  need(!['1','true'].includes(attr(source,'applyProtection')??'')&&!one(source,'protection'),'Protected source style');
  need(Array.from({length:source.attributes.length},(_,i)=>source.attributes.item(i)!).every(a=>a.namespaceURI===XMLNS||!a.namespaceURI),'Unknown style attribute');
  const parentTable=this.table('cellStyleXfs','xf'),parent=parentTable.children[index(attr(source,'xfId'),parentTable.children.length)]!,xf=clone(source);
  const component=(attribute:string,name:string,item:string)=>{const t=this.table(name,item),old=index(attr(source,attribute)??attr(parent,attribute),t.children.length);return {old,node:clone(t.children[old]!)};};
  const mark=(prop:string)=>xf.setAttribute('apply'+prop,'1');
  if(changes.font.length){
   const {old,node}=component('fontId','fonts','font');
   for(const k of changes.font){
    const v=newFont[k];
    if(k==='fontFamily'){need(typeof v==='string'&&v.length>0,'Invalid font family');this.set(node,'name',{val:v});this.remove(node,'scheme');}
    else if(k==='fontSize'){need(typeof v==='number'&&v>0,'Invalid font size');this.set(node,'sz',{val:String(v/12700)});}
    else if(k==='color'){this.set(node,'color',v?{rgb:color(v as Color)}:undefined);}
    else {this.set(node,({bold:'b',italic:'i',underline:'u'} as const)[k],v?{}:undefined);}
   }
   const newId=this.append('fonts','font',node,canonical([old,changes.font.map(k=>[k,newFont[k]])]));xf.setAttribute('fontId',String(newId));mark('Font');
  }
  if(changes.alignment.length){
   let n=one(xf,'alignment');if(!n){n=one(parent,'alignment')?clone(one(parent,'alignment')!):this.child('alignment');xf.insertBefore(n,one(xf,'protection')??one(xf,'extLst')??null);}
   for(const k of changes.alignment){
    const name=({alignment:'horizontal',verticalAlignment:'vertical',wrapText:'wrapText'} as const)[k],v=b[k];
    if(v===undefined)n.removeAttribute(name);
    else if(k==='alignment')n.setAttribute(name,({start:'left',center:'center',end:'right',justify:'justify'} as const)[v as NonNullable<CellStyle['alignment']>]);
    else if(k==='wrapText')n.setAttribute(name,v?'1':'0');else n.setAttribute(name,String(v));
   }mark('Alignment');
  }
  if(changes.fill){
   const node=this.child('fill'),pattern=this.child('patternFill',{patternType:b.fill?'solid':'none'});
   if(b.fill){pattern.appendChild(this.child('fgColor',{rgb:color(b.fill)}));pattern.appendChild(this.child('bgColor',{indexed:'64'}));}
   node.appendChild(pattern);xf.setAttribute('fillId',String(this.append('fills','fill',node,canonical(b.fill))));mark('Fill');
  }
  if(changes.border){
   const {old,node}=component('borderId','borders','border');
   need(overlaySourceBorderSupported(node,this.pkg,this.options),'Unsupported source border must remain unchanged');
   const requested=Object.fromEntries(borderKeys.filter(k=>b[k]!==undefined).map(k=>[k,b[k]])) as CellStyle;
   const generated=parseXml('<root xmlns="'+S+'">'+overlayCellBorderXml(requested)+'</root>',this.options).documentElement!;
   const newBorder=childElements(generated)[0]!;
   xf.setAttribute('borderId',String(this.append('borders','border',this.doc.importNode(newBorder,true) as Element,canonical([old,requested]))));mark('Border');
  }
  if(changes.format){xf.setAttribute('numFmtId',String(this.formatId(after?.numberFormat??'General')));mark('NumberFormat');}
  const newId=this.append('cellXfs','xf',xf,key);this.cache.set(key,newId);cell.setAttribute('s',String(newId));
 }
 output():Uint8Array|undefined{return this.changed?serializeXml(this.doc,this.options):undefined;}
}
