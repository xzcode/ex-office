// SPDX-License-Identifier: MIT
/** Closed Transitional XLSX profile. Unknown dependent parts/markup are not editable.
 * Source: ECMA-376 Part 1 SpreadsheetML, Part 2 OPC. No external Office engine.
 * Calculated caches are derived from the shared Office EX workbook model.
 */
import { XMLSerializer, type Element, type Document } from '@xmldom/xmldom';
import { assert, assertCellAddress, OfficeError } from '@office-ex/contracts';
import { createDocument, validateDocument, validateCell, type SheetsDocument, type Sheet, type Cell, type CellStyle, type CellProtection,type SheetProtection,type WorkbookProtection, type CellBorderSide,type CellBorderEdge, type CellBorderLine,type SheetConditionalRule,type NumericConditionalRule,type ConditionalThreshold,type ConditionalIconSet,CONDITIONAL_ICON_SETS,type SheetValidationRule,type ConditionalCellStyle,type SheetNamedStyle,type SheetRichFont,type SheetRichRun,type SheetPhonetics,type Color, type TextStyle,type SheetAutoFilter,type SheetTable,type SheetRange,type SheetPrintSettings,type DeepReadonly } from '@office-ex/core';
import { formulaToXlsx, formulaFromXlsx, columnName, columnNumber, parseFormula, formulaIsSupported, validateDefinedNameProfile, validateConditionalProfile, validateDataValidationProfile, validatePivotProfile, visibleDefinedNames, WorkbookCalculator, calculationKey, filterDataRows, type CalculatedValue, type WorkbookSnapshot } from '@office-ex/sheets';
import { openOpc, takeInspectedWorksheet, type OpcPackage, type OpcRelationship } from './opc.js';
import { parseXml, childElements, isIgnorableRootDeclaration } from './xml.js';
import { writeZip } from './zip.js';
import type { ContainerOptions } from './limits.js';
import {readChartGraph,createChartGraph,chartRelationFile,type SheetChartGraph} from './sheets-charts.js';
import {createPivotGraph,readPivotGraphs,pivotCachesXml,pivotSignature,type PivotGraph} from './sheets-pivots.js';
import {writeDynamicArrayMetadata,readDynamicArrayMetadata,DYNAMIC_ARRAY_METADATA_REL,DYNAMIC_ARRAY_METADATA_TYPE} from './sheets-dynamic-arrays.js';

const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG='http://schemas.openxmlformats.org/package/2006';
const CT='application/vnd.openxmlformats-officedocument.spreadsheetml.';
const DECL='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const XMLNS='http://www.w3.org/2000/xmlns/';
const XML='http://www.w3.org/XML/1998/namespace';
const A='http://schemas.openxmlformats.org/drawingml/2006/main',CP=PKG+'/metadata/core-properties',EP='http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const CORE_REL=PKG+'/relationships/metadata/core-properties',EXT_REL=REL+'/extended-properties';
const VT='http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const encoder=new TextEncoder(),serializer=new XMLSerializer();
const xmlBytes=(doc:Document)=>encoder.encode(serializer.serializeToString(doc));
const canonical=(v:unknown):string=>v===undefined?'undefined':v===null||typeof v!=='object'?JSON.stringify(v):Array.isArray(v)?'['+v.map(canonical).join(',')+']':'{'+Object.entries(v).filter(([,v])=>v!==undefined).sort(([a],[b])=>a.localeCompare(b)).map(([k,v])=>JSON.stringify(k)+':'+canonical(v)).join(',')+'}';
const same=(a:unknown,b:unknown)=>canonical(a)===canonical(b);
const relationFile=(path:string)=>{const i=path.lastIndexOf('/');return path.slice(0,i+1)+'_rels/'+path.slice(i+1)+'.rels';};

const builtins:Readonly<Record<number,string>>={0:'General',1:'0',2:'0.00',3:'#,##0',4:'#,##0.00',9:'0%',10:'0.00%',11:'0.00E+00',14:'mm-dd-yy',20:'h:mm',21:'h:mm:ss',22:'m/d/yy h:mm',49:'@'};
const FONT_KEYS=['fontFamily','fontSize','bold','italic','underline','color'] as const;
const STYLE_KEYS=[...FONT_KEYS,'fill','border','borderEdges','diagonalBorder','alignment','verticalAlignment','wrapText'];
const ERROR=new Set(['#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A','#SPILL!','#CALC!']);
function requireProfile(condition:unknown,detail:string):asserts condition{if(!condition)throw new OfficeError('unsupported','XLSX profile: '+detail);}
function esc(s:string):string{requireProfile(!/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(s),'XML text contains unsupported controls');return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;').replace(/\r/g,'&#13;');}
function encodeText(s:string):string{return esc(s.replace(/_x[0-9a-f]{4}_/gi,m=>'_x005F_'+m.slice(1)));}
function decodeText(s:string):string{return s.replace(/_x([0-9a-f]{4})_/gi,(_,hex:string)=>String.fromCharCode(parseInt(hex,16)));}
function attrs(el:Element,allowed:readonly string[]):void{
  for(let i=0;i<el.attributes.length;i++){const a=el.attributes.item(i)!;if(a.namespaceURI===XMLNS||isIgnorableRootDeclaration(el,a))continue;
    const key=a.namespaceURI===REL?'r:'+a.localName:a.namespaceURI===XML?'xml:'+a.localName:!a.namespaceURI?a.name:'?'+a.name;
    requireProfile(allowed.includes(key),'Unknown attribute '+key+' on '+el.localName);
  }
}
function nodes(el:Element,allowed:readonly string[]):Element[]{for(let n=el.firstChild;n;n=n.nextSibling)requireProfile(n.nodeType===1||n.nodeType===3&&!(n.nodeValue??'').trim(),'Unexpected XML content');const children=childElements(el);for(const e of children)requireProfile(e.namespaceURI===NS&&allowed.includes(e.localName??''),'Unknown element '+e.localName+' in '+el.localName);return children;}
function root(bytes:Uint8Array,name:string,options:ContainerOptions):Element{const el=parseXml(bytes,options).documentElement;requireProfile(el?.namespaceURI===NS&&el.localName===name,'Unexpected XML root');return el;}
function get(el:Element,name:string):string|undefined{return el.hasAttribute(name)?el.getAttribute(name)??undefined:undefined;}
function one(items:Element[],name:string,required=true):Element|undefined{const found=items.filter(x=>x.localName===name);requireProfile(found.length<2&&(!required||found.length===1),'Invalid '+name+' cardinality');return found[0];}
function integer(s:string|undefined,min:number,max:number):number{requireProfile(s!==undefined&&/^\d+$/.test(s),'Invalid integer');const v=Number(s);requireProfile(Number.isSafeInteger(v)&&v>=min&&v<=max,'Integer out of range');return v;}
function decimal(s:string|undefined,min=-Number.MAX_VALUE,max=Number.MAX_VALUE):number{requireProfile(s!==undefined&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(s),'Invalid numeric value');const n=Number(s);requireProfile(Number.isFinite(n)&&n>=min&&n<=max,'Numeric value out of range');return n;}
function flag(s:string|undefined,fallback=false):boolean{if(s===undefined)return fallback;requireProfile(['0','1','true','false'].includes(s),'Invalid boolean');return s==='1'||s==='true';}
function leaf(e:Element,allowed:readonly string[]=[]):string{attrs(e,allowed);for(let n=e.firstChild;n;n=n.nextSibling)requireProfile(n.nodeType===3||n.nodeType===4,'Unexpected nested markup');return e.textContent??'';}
function plain(e:Element,allowed:readonly string[]=[]):void{requireProfile(leaf(e,allowed)==='','Unexpected leaf text');}
function coordinate(s:string|undefined):[number,number]{const m=/^([A-Z]{1,3})([1-9]\d*)$/.exec(s??'');requireProfile(m,'Invalid cell address');const row=Number(m[2]),col=columnNumber(m[1]);assertCellAddress(row,col);return [row,col];}
function range(s:string|undefined){const [a,b,...rest]=(s??'').split(':');requireProfile(a&&b&&!rest.length,'Invalid range');const [r,c]=coordinate(a),[rr,cc]=coordinate(b);requireProfile(rr>=r&&cc>=c,'Invalid range order');return {row:r,column:c,rowCount:rr-r+1,columnCount:cc-c+1};}
function address(row:number,col:number){return columnName(col)+row;}
const arrayRange=(value:string|undefined):SheetRange=>{if(value?.includes(':'))return range(value);const [row,column]=coordinate(value);return {row,column,rowCount:1,columnCount:1};};
const arrayRef=(r:DeepReadonly<SheetRange>)=>r.rowCount===1&&r.columnCount===1?address(r.row,r.column):rangeRef(r);
const rangeRef=(r:DeepReadonly<SheetRange>)=>address(r.row,r.column)+':'+address(r.row+r.rowCount-1,r.column+r.columnCount-1);
const filterDbRef=(name:string,r:DeepReadonly<SheetRange>)=>"'"+name.replaceAll("'","''")+"'!$"+columnName(r.column)+"$"+r.row+":$"+columnName(r.column+r.columnCount-1)+"$"+(r.row+r.rowCount-1);
const nativeWildcardEscape=(s:string)=>s.replace(/[~*?]/g,c=>'~'+c);
function nativeWildcardLiteral(s:string):string{
 let out='';
 for(let i=0;i<s.length;i++){
  const c=s[i]!;
  if(c==='~'){const next=s[++i];requireProfile(next&&['~','*','?'].includes(next),'Unsupported filter wildcard escape');out+=next;}
  else {requireProfile(c!=='*'&&c!=='?','Unsupported filter wildcard pattern');out+=c;}
 }
 return out;
}
function autoFilterXml(filter:DeepReadonly<SheetAutoFilter>):string{
 const children=filter.criteria.map(c=>{
  let xml='';
  if(c.operator==='blank')xml='<filters blank="1"/>';
  else if(c.operator==='equal')xml='<filters><filter val="'+encodeText(c.value)+'"/></filters>';
  else{
   const operator=c.operator==='contains'?'equal':c.operator==='notBlank'?'notEqual':c.operator==='greater'?'greaterThan':'lessThan';
   const value=c.operator==='contains'?'*'+nativeWildcardEscape(c.value)+'*':c.operator==='notBlank'?'':c.value;
   xml='<customFilters><customFilter operator="'+operator+'" val="'+encodeText(value)+'"/></customFilters>';
  }
  return '<filterColumn colId="'+(c.column-filter.range.column)+'">'+xml+'</filterColumn>';
 }).join('');
 return '<autoFilter ref="'+rangeRef(filter.range)+'">'+children+'</autoFilter>';
}
function readAutoFilter(el:Element,tableId?:number):SheetAutoFilter{
 attrs(el,['ref']);const r=range(get(el,'ref')),criteria:SheetAutoFilter['criteria']=[];
 for(const col of nodes(el,['filterColumn'])){
  attrs(col,['colId','hiddenButton','showButton']);
  requireProfile(!flag(get(col,'hiddenButton'))&&flag(get(col,'showButton'),true),'Custom hidden filter button');
  const column=r.column+integer(get(col,'colId'),0,r.columnCount-1),children=nodes(col,['filters','customFilters']);
  if(!children.length)continue;
  requireProfile(children.length===1,'Multiple filter modes');
  const e=children[0]!;
  if(e.localName==='filters'){
   attrs(e,['blank']);const values=nodes(e,['filter']),blank=flag(get(e,'blank'));
   requireProfile(blank?values.length===0:values.length===1,'Multiple filter values are outside the initial native profile');
   if(blank)criteria.push({column,operator:'blank',value:''});
   else{plain(values[0]!,['val']);const value=get(values[0]!,'val');requireProfile(value!==undefined&&value!=='','Empty native filter list value');criteria.push({column,operator:'equal',value:decodeText(value)});}
  }else{
   attrs(e,['and']);const values=nodes(e,['customFilter']);requireProfile(values.length===1,'Multiple custom predicates per column are outside the profile');
   const raw=values[0]!;plain(raw,['operator','val']);const op=get(raw,'operator')??'equal',v=get(raw,'val');requireProfile(v!==undefined,'Missing native filter operand');const value=decodeText(v);
   if(op==='equal'){
    if(value.startsWith('*')&&value.endsWith('*')&&value.length>2)criteria.push({column,operator:'contains',value:nativeWildcardLiteral(value.slice(1,-1))});
    else if(value==='')criteria.push({column,operator:'blank',value:''});
    else criteria.push({column,operator:'equal',value:nativeWildcardLiteral(value)});
   }else if(op==='notEqual'&&value==='')criteria.push({column,operator:'notBlank',value:''});
   else{requireProfile(op==='greaterThan'||op==='lessThan','Unsupported custom filter operator');decimal(value);criteria.push({column,operator:op==='greaterThan'?'greater':'less',value});}
  }
 }
 return {range:r,criteria,...(tableId!==undefined?{tableId}:{})};
}
interface TableGraph {tables:SheetTable[];filter?:SheetAutoFilter;parts:string[];typedParts:string[]}
function readTableGraph(opc:OpcPackage,worksheet:string,el:Element,options:ContainerOptions,expected:Set<string>):TableGraph{
 attrs(el,['count']);const refs=nodes(el,['tablePart']),rels=opc.relationships.get(worksheet)??[];
 requireProfile(refs.length>0&&refs.length<=32&&refs.length===rels.length&&integer(get(el,'count'),1,32)===refs.length,'Invalid table relationship count');
 const parts=[relationFile(worksheet)],typedParts:string[]=[],tables:SheetTable[]=[];let filter:SheetAutoFilter|undefined;
 requireProfile(!expected.has(parts[0]!)&&opc.parts.has(parts[0]!),'Missing table relationships');expected.add(parts[0]!);
 for(const ref of refs){
  plain(ref,['r:id']);const id=ref.getAttributeNS(REL,'id'),rel=rels.find(r=>r.id===id);
  requireProfile(rel?.type===REL+'/table'&&rel.mode==='Internal'&&rel.targetPart&&!rel.fragment,'Invalid worksheet table relationship');
  const path=rel.targetPart;requireProfile(!expected.has(path)&&opc.parts.has(path)&&opc.contentTypes.get(path)===CT+'table+xml'&&!(opc.relationships.get(path)??[]).length,'Missing or aliased table part');expected.add(path);parts.push(path);typedParts.push(path);
  const top=root(opc.parts.get(path)!,'table',options);attrs(top,['id','name','displayName','ref','headerRowCount','totalsRowCount','totalsRowShown','tableType']);
  requireProfile((get(top,'headerRowCount')??'1')==='1'&&(get(top,'totalsRowCount')??'0')==='0'&&!flag(get(top,'totalsRowShown'))&&(get(top,'tableType')??'worksheet')==='worksheet','Unsupported table totals, header or type');
  const name=get(top,'displayName');requireProfile(name&&(!get(top,'name')||get(top,'name')===name),'Invalid table name');
  const tableId=integer(get(top,'id'),1,2147483647),r=range(get(top,'ref')),children=nodes(top,['autoFilter','tableColumns','tableStyleInfo']);
  const af=one(children,'autoFilter',false),cols=one(children,'tableColumns')!;attrs(cols,['count']);
  const columns=nodes(cols,['tableColumn']).map(c=>{plain(c,['id','name']);const n=get(c,'name');requireProfile(n,'Missing table column name');return {id:integer(get(c,'id'),1,2147483647),name:decodeText(n)};});
  requireProfile(integer(get(cols,'count'),1,16384)===columns.length&&r.columnCount===columns.length,'Table column count mismatch');
  const table:SheetTable={id:tableId,name,range:r,columns,filterEnabled:!!af};
  const style=one(children,'tableStyleInfo',false);
  if(style){plain(style,['name','showFirstColumn','showLastColumn','showRowStripes','showColumnStripes']);const name=get(style,'name');requireProfile(name,'Missing built-in table style name');table.style={name,firstColumn:flag(get(style,'showFirstColumn')),lastColumn:flag(get(style,'showLastColumn')),rowStripes:flag(get(style,'showRowStripes')),columnStripes:flag(get(style,'showColumnStripes'))};}
  if(af){const f=readAutoFilter(af,tableId);requireProfile(same(f.range,r),'Table filter range mismatch');if(f.criteria.length){requireProfile(!filter,'Multiple active table filters outside profile');filter=f;}}
  tables.push(table);
 }
 return {tables,filter,parts,typedParts};
}
function createTableGraph(worksheet:string,tables:readonly DeepReadonly<SheetTable>[],filter:DeepReadonly<SheetAutoFilter>|undefined,parts:Map<string,Uint8Array>,allocate:(prefix:string)=>string):{tableParts:string;types:{path:string;type:string}[]}{
 if(!tables.length)return {tableParts:'',types:[]};
 const types:{path:string;type:string}[]=[],rels:string[]=[],refs:string[]=[];
 for(const [i,table]of tables.entries()){
  const path=allocate('xl/tables/oex-table-'),rid='rIdOexTable'+(i+1);
  types.push({path,type:CT+'table+xml'});rels.push('<Relationship Id="'+rid+'" Type="'+REL+'/table" Target="/'+path+'"/>');refs.push('<tablePart r:id="'+rid+'"/>');
  const af=table.filterEnabled?autoFilterXml(filter?.tableId===table.id?filter:{range:table.range,criteria:[]}):'';
  const style=table.style?'<tableStyleInfo name="'+esc(table.style.name)+'" showFirstColumn="'+Number(table.style.firstColumn)+'" showLastColumn="'+Number(table.style.lastColumn)+'" showRowStripes="'+Number(table.style.rowStripes)+'" showColumnStripes="'+Number(table.style.columnStripes)+'"/>':'';
  parts.set(path,encoder.encode(DECL+'<table xmlns="'+NS+'" id="'+table.id+'" name="'+esc(table.name)+'" displayName="'+esc(table.name)+'" ref="'+rangeRef(table.range)+'" totalsRowShown="0">'+af+'<tableColumns count="'+table.columns.length+'">'+table.columns.map(c=>'<tableColumn id="'+c.id+'" name="'+encodeText(c.name)+'"/>').join('')+'</tableColumns>'+style+'</table>'));
 }
 parts.set(relationFile(worksheet),encoder.encode(DECL+'<Relationships xmlns="'+PKG+'/relationships">'+rels.join('')+'</Relationships>'));
 return {tableParts:'<tableParts xmlns:r="'+REL+'" count="'+tables.length+'">'+refs.join('')+'</tableParts>',types};
}
function filterHidden(document:WorkbookSnapshot,sheet:WorkbookSnapshot['sheets'][number]):Set<number>{
 return sheet.autoFilter?filterDataRows({document,revision:0,contentId:''},sheet.id,sheet.autoFilter).hidden:new Set();
}
const printQuote=(name:string)=>"'"+name.replace(/'/g,"''")+"'!";
const printRef=(name:string,r:DeepReadonly<SheetRange>)=>printQuote(name)+'$'+columnName(r.column)+'$'+r.row+':$'+columnName(r.column+r.columnCount-1)+'$'+(r.row+r.rowCount-1);
function printDefinedNames(document:WorkbookSnapshot):string{
 return document.sheets.map((sh,i)=>{
  const p=sh.print;if(!p)return '';
  const entry=(name:string,ref:string)=>'<definedName name="_xlnm.'+name+'" localSheetId="'+i+'">'+esc(ref)+'</definedName>';
  const titles=[p.repeatRows?printQuote(sh.name)+'$'+p.repeatRows.first+':$'+p.repeatRows.last:'',p.repeatColumns?printQuote(sh.name)+'$'+columnName(p.repeatColumns.first)+':$'+columnName(p.repeatColumns.last):''].filter(Boolean);
  return (p.area?entry('Print_Area',printRef(sh.name,p.area)):'')+(titles.length?entry('Print_Titles',titles.join(',')):'');
 }).join('');
}
const PRINT_IDS={letter:'1',legal:'5',a3:'8',a4:'9'} as const;
function printXml(p:DeepReadonly<SheetPrintSettings>|undefined):{properties:string;body:string}{
 if(!p)return {properties:'',body:''};
 const properties=p.fit?'<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>':'';
 const flags=[['gridLines',p.gridLines],['headings',p.headings],['horizontalCentered',p.horizontalCentered],['verticalCentered',p.verticalCentered]].filter(([,v])=>v);
 const opts=flags.length?'<printOptions '+flags.map(([k])=>k+'="1"').join(' ')+'/>':'';
 const margins=p.margins?'<pageMargins '+['left','right','top','bottom','header','footer'].map(k=>k+'="'+p.margins![k as keyof typeof p.margins]/914400+'"').join(' ')+'/>':'';
 const setup=[p.paper?'paperSize="'+PRINT_IDS[p.paper]+'"':'',p.orientation?'orientation="'+p.orientation+'"':'',p.scale!==undefined?'scale="'+p.scale+'"':'',p.fit?'fitToWidth="'+p.fit.width+'" fitToHeight="'+p.fit.height+'"':'',p.order?'pageOrder="'+p.order+'"':''].filter(Boolean);
 const page=setup.length?'<pageSetup '+setup.join(' ')+'/>':'';
 const hf=p.header||p.footer?'<headerFooter>'+(p.header?'<oddHeader>'+esc('&C'+p.header)+'</oddHeader>':'')+(p.footer?'<oddFooter>'+esc('&C'+p.footer)+'</oddFooter>':'')+'</headerFooter>':'';
 const breaks=(name:string,items:readonly number[]|undefined,max:number)=>items?.length?'<'+name+' count="'+items.length+'" manualBreakCount="'+items.length+'">'+items.map(n=>'<brk id="'+(n-1)+'" min="0" max="'+max+'" man="1"/>').join('')+'</'+name+'>':'';
 return {properties,body:opts+margins+page+hf+breaks('rowBreaks',p.rowBreaks,16383)+breaks('colBreaks',p.columnBreaks,1048575)};
}
function readPrintSettings(elements:Element[]):SheetPrintSettings|undefined{
 const out:SheetPrintSettings={};
 const properties=one(elements,'sheetPr',false),setupPr=properties?one(childElements(properties),'pageSetUpPr',false):undefined,fit=setupPr&&flag(get(setupPr,'fitToPage'));
 const opts=one(elements,'printOptions',false);
 if(opts){plain(opts,['horizontalCentered','verticalCentered','headings','gridLines','gridLinesSet']);for(const k of ['horizontalCentered','verticalCentered','headings','gridLines'] as const)if(flag(get(opts,k)))out[k]=true;}
 const m=one(elements,'pageMargins',false);if(m){const v=(k:string)=>Math.round(decimal(get(m,k),0,100)*914400);out.margins={left:v('left'),right:v('right'),top:v('top'),bottom:v('bottom'),header:v('header'),footer:v('footer')};}
 const setup=one(elements,'pageSetup',false);
 if(setup){
  plain(setup,['paperSize','scale','orientation','fitToWidth','fitToHeight','pageOrder','useFirstPageNumber','firstPageNumber','blackAndWhite','draft','cellComments','errors','horizontalDpi','verticalDpi','copies']);
  requireProfile(!flag(get(setup,'useFirstPageNumber'))&&(get(setup,'firstPageNumber')??'1')==='1'&&!flag(get(setup,'blackAndWhite'))&&!flag(get(setup,'draft'))&&(get(setup,'cellComments')??'none')==='none'&&(get(setup,'errors')??'displayed')==='displayed'&&(get(setup,'copies')??'1')==='1','Unsupported print setup attributes');
  for(const key of ['horizontalDpi','verticalDpi'])if(get(setup,key)!==undefined)integer(get(setup,key),1,9600);
  const paper=get(setup,'paperSize');if(paper!==undefined){const k=Object.entries(PRINT_IDS).find(([,n])=>n===paper)?.[0];requireProfile(k,'Unsupported print paper size');out.paper=k as SheetPrintSettings['paper'];}
  const orientation=get(setup,'orientation');if(orientation&&orientation!=='default'){requireProfile(orientation==='portrait'||orientation==='landscape','Unsupported print orientation');out.orientation=orientation;}
  const order=get(setup,'pageOrder');if(order){requireProfile(order==='downThenOver'||order==='overThenDown','Unsupported print page order');if(order==='overThenDown')out.order=order;}
  if(fit){out.fit={width:integer(get(setup,'fitToWidth')??'1',0,100),height:integer(get(setup,'fitToHeight')??'1',0,100)};}
  else{if(get(setup,'scale')!==undefined)out.scale=integer(get(setup,'scale'),10,400);requireProfile(get(setup,'fitToWidth')===undefined&&get(setup,'fitToHeight')===undefined,'Inactive fit settings outside print profile');}
 }else requireProfile(!fit,'Missing fit page setup');
 const hf=one(elements,'headerFooter',false);
 if(hf){attrs(hf,['differentOddEven','differentFirst','scaleWithDoc','alignWithMargins']);requireProfile(!flag(get(hf,'differentOddEven'))&&!flag(get(hf,'differentFirst'))&&flag(get(hf,'scaleWithDoc'),true)&&flag(get(hf,'alignWithMargins'),true),'Unsupported header/footer variants');const children=nodes(hf,['oddHeader','oddFooter','evenHeader','evenFooter','firstHeader','firstFooter']);for(const tag of ['evenHeader','evenFooter','firstHeader','firstFooter']){const e=one(children,tag,false);if(e)requireProfile(!leaf(e),'Nonempty unsupported header/footer variant');}
  for(const [tag,key]of [['oddHeader','header'],['oddFooter','footer']] as const){const e=one(children,tag,false);if(e){const v=leaf(e);if(v){requireProfile(v.startsWith('&C')&&!/&(?:[^&PNAF]|$)/.test(v.slice(2).replace(/&&/g,'')),'Only simple centered headers/footers are supported');if(v.length>2)out[key]=v.slice(2);}}}
 }
 for(const [tag,key,max,limit]of [['rowBreaks','rowBreaks',16383,1048576],['colBreaks','columnBreaks',1048575,16384]] as const){
  const e=one(elements,tag,false);if(!e)continue;attrs(e,['count','manualBreakCount']);const b=nodes(e,['brk']);
  requireProfile(integer(get(e,'count')??String(b.length),0,128)===b.length&&integer(get(e,'manualBreakCount')??String(b.length),0,128)===b.length,'Nonmanual or mismatched print breaks');
  const values=b.map(n=>{plain(n,['id','min','max','man','pt']);requireProfile(flag(get(n,'man'))&&!flag(get(n,'pt'))&&integer(get(n,'min')??'0',0,max)===0&&integer(get(n,'max')??String(max),0,max)===max,'Partial or automatic page break outside profile');return integer(get(n,'id'),1,limit-1)+1;}).sort((a,b)=>a-b);
  if(values.length)out[key]=values;
 }
 return Object.keys(out).length?out:undefined;
}
function readPrintName(e:Element,sh:Sheet):void{
 const name=get(e,'name'),value=leaf(e,['name','localSheetId','hidden']);
 requireProfile(!flag(get(e,'hidden')),'Hidden print name outside profile');
 const p=sh.print??(sh.print={}),prefix=printQuote(sh.name),raw=sh.name+'!';
 const bare=(v:string)=>{if(v.startsWith(prefix))return v.slice(prefix.length);requireProfile(/^[A-Za-z0-9_.]+$/.test(sh.name)&&v.startsWith(raw),'Print name references another worksheet');return v.slice(raw.length);};
 if(name==='_xlnm.Print_Area'){
  requireProfile(!p.area,'Duplicate print area');const r=bare(value);requireProfile(/^\$[A-Z]{1,3}\$\d+(?::\$[A-Z]{1,3}\$\d+)?$/.test(r),'Only a single rectangular print area is supported');
  const v=r.replace(/\$/g,'');p.area=v.includes(':')?range(v):range(v+':'+v);
 }else{
  requireProfile(!p.repeatRows&&!p.repeatColumns,'Duplicate print titles');
  // Commas within quoted worksheet names must not split the reference.
  const refs=value.match(/(?:'(?:[^']|'')*'|[^!,]+)!\$[^,]+/g)??[];
  requireProfile(refs.length>=1&&refs.length<=2&&refs.join(',')===value,'Unsupported print titles');
  for(const ref of refs){const r=bare(ref);let m=/^\$(\d+):\$(\d+)$/.exec(r);if(m){requireProfile(!p.repeatRows,'Duplicate repeated rows');p.repeatRows={first:integer(m[1],1,1048576),last:integer(m[2],1,1048576)};}else{m=/^\$([A-Z]{1,3}):\$([A-Z]{1,3})$/.exec(r);requireProfile(m&&!p.repeatColumns,'Unsupported repeated columns');p.repeatColumns={first:columnNumber(m[1]!),last:columnNumber(m[2]!)};}}
 }
}
function filterNames(document:WorkbookSnapshot):string{
 const filters=document.sheets.map((s,i)=>s.autoFilter&&s.autoFilter.tableId===undefined?'<definedName name="_xlnm._FilterDatabase" localSheetId="'+i+'" hidden="1">'+esc(filterDbRef(s.name,s.autoFilter.range))+'</definedName>':'').join('');
 const named=(document.definedNames??[]).map(d=>{
  const index=d.sheetId===undefined?undefined:document.sheets.findIndex(s=>s.id===d.sheetId);
  requireProfile(index===undefined||index>=0,'Unknown defined name scope');
  return '<definedName name="'+esc(d.name)+'"'+(index===undefined?'':' localSheetId="'+index+'"')+(d.comment===undefined?'':' comment="'+esc(d.comment)+'"')+'>'+esc(formulaToXlsx(d.source).slice(1))+'</definedName>';
 }).join('');
 const defs=filters+named+printDefinedNames(document);
 return defs?'<definedNames>'+defs+'</definedNames>':'';

}
function rgb(c:Color):string{requireProfile(c.kind==='rgba'&&c.alpha===255,'Only opaque RGB cell colors supported');return 'FF'+[c.red,c.green,c.blue].map(n=>n.toString(16).padStart(2,'0')).join('').toUpperCase();}
type Rgba=Extract<Color,{kind:'rgba'}>;
interface ColorContext {palette?:Rgba[];indexed?:Rgba[];majorFont?:string;minorFont?:string}
function hexColor(value:string|undefined):Rgba{
 requireProfile(value&&/^[0-9A-F]{6}$/i.test(value),'Invalid RGB color');
 return {kind:'rgba',red:parseInt(value.slice(0,2),16),green:parseInt(value.slice(2,4),16),blue:parseInt(value.slice(4,6),16),alpha:255};
}
function readArgb(value:string|undefined):Rgba{
 // Spreadsheet RGB colors do not use an alpha channel for cell painting.
 // Accept normal FF and zero-prefixed RGB (common OpenPyXL indexed palette).
 requireProfile(value&&/^(?:FF|00)[0-9A-F]{6}$/i.test(value),'Unsupported transparent cell color');
 return hexColor(value.slice(2));
}
function tintColor(color:Rgba,tint:number):Rgba{
 if(!tint)return color;
 const r=color.red/255,g=color.green/255,b=color.blue/255,max=Math.max(r,g,b),min=Math.min(r,g,b),d=max-min,l=(max+min)/2;
 let h=0,s=0;
 if(d){s=d/(1-Math.abs(2*l-1));h=max===r?((g-b)/d+6)%6:max===g?(b-r)/d+2:(r-g)/d+4;h/=6;}
 const next=tint<0?l*(1+tint):l+(1-l)*tint;
 const c=(1-Math.abs(2*next-1))*s,x=c*(1-Math.abs((h*6)%2-1)),m=next-c/2,i=Math.floor(h*6);
 const rgb=([ [c,x,0],[x,c,0],[0,c,x],[0,x,c],[x,0,c],[c,0,x] ][i]??[c,x,0]).map(v=>Math.max(0,Math.min(255,Math.round((v+m)*255))));
 return {kind:'rgba',red:rgb[0]!,green:rgb[1]!,blue:rgb[2]!,alpha:255};
}
const standardIndexed=['000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF','000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF','800000','008000','000080','808000','800080','008080','C0C0C0','808080','9999FF','993366','FFFFCC','CCFFFF','660066','FF8080','0066CC','CCCCFF','000080','FF00FF','FFFF00','00FFFF','800080','800000','008080','0000FF','00CCFF','CCFFFF','CCFFCC','FFFF99','99CCFF','FF99CC','CC99FF','FFCC99','3366FF','33CCCC','99CC00','FFCC00','FF9900','FF6600','666699','969696','003366','339966','003300','333300','993300','993366','333399','333333'].map(hexColor);
function readRgb(e:Element,context:ColorContext={}):Color{
 plain(e,['rgb','theme','indexed','auto','tint']);
 const kinds=['rgb','theme','indexed','auto'].filter(k=>get(e,k)!==undefined);requireProfile(kinds.length===1,'Ambiguous color source');
 let color:Rgba;const kind=kinds[0]!;
 if(kind==='rgb')color=readArgb(get(e,kind));
 else if(kind==='theme'){const index=integer(get(e,kind),0,11);requireProfile(context.palette?.[index],'Missing workbook theme color');color=context.palette[index]!;}
 else if(kind==='indexed'){const index=integer(get(e,kind),0,65);const palette=context.indexed??standardIndexed;requireProfile(index<64?palette[index]:true,'Missing indexed color');color=index===64?hexColor('000000'):index===65?hexColor('FFFFFF'):palette[index]!;}
 else{requireProfile(flag(get(e,'auto')),'Unsupported automatic color');color=hexColor('000000');}
 return tintColor(color,get(e,'tint')===undefined?0:decimal(get(e,'tint'),-1,1));
}
function readWorkbookTheme(bytes:Uint8Array,options:ContainerOptions):ColorContext{
 const top=parseXml(bytes,options).documentElement!;
 requireProfile(top.namespaceURI===A&&top.localName==='theme','Unexpected theme root');
 const unique=(e:Element,local:string)=>{const found=childElements(e).filter(c=>c.namespaceURI===A&&c.localName===local);requireProfile(found.length===1,'Missing or duplicate theme '+local);return found[0]!;};
 const elements=unique(top,'themeElements'),scheme=unique(elements,'clrScheme'),fontScheme=unique(elements,'fontScheme');
 const palette=['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'].map(key=>{
  const item=unique(scheme,key),nodes=childElements(item);requireProfile(nodes.length===1&&nodes[0]!.namespaceURI===A&&!childElements(nodes[0]!).length,'Unsupported theme color transforms');
  const c=nodes[0]!;requireProfile(c.localName==='srgbClr'||c.localName==='sysClr','Unsupported theme color type');
  return hexColor(get(c,c.localName==='sysClr'?'lastClr':'val'));
 });
 const font=(kind:string)=>{const value=get(unique(unique(fontScheme,kind),'latin'),'typeface');requireProfile(value,'Missing theme font');return value;};
 return {palette,majorFont:font('majorFont'),minorFont:font('minorFont')};
}
function styleCheck(s:TextStyle|CellStyle,base=false):void{requireProfile(Object.keys(s).every(k=>(base?FONT_KEYS:STYLE_KEYS).includes(k as never)),'Cell style includes unsupported properties');}
function fontXml(s:TextStyle):string{requireProfile(s.fontFamily&&s.fontSize,'Workbook font needs family and size');return '<font><sz val="'+s.fontSize/12700+'"/><name val="'+esc(s.fontFamily)+'"/>'+(s.bold?'<b/>':'')+(s.italic?'<i/>':'')+(s.underline?'<u/>':'')+(s.color?'<color rgb="'+rgb(s.color)+'"/>':'')+'</font>';}
function readFont(e:Element,context:ColorContext):TextStyle{attrs(e,[]);const c=nodes(e,['sz','name','b','i','u','color','family','scheme','charset']);const name=one(c,'name')!,sz=one(c,'sz')!;plain(name,['val']);plain(sz,['val']);const result:TextStyle={fontFamily:get(name,'val'),fontSize:Math.round(decimal(get(sz,'val'),.01,1638)*12700)};requireProfile(result.fontFamily,'Missing font name');
  for(const [node,key] of [['b','bold'],['i','italic'],['u','underline']] as const){const e=one(c,node,false);if(e){plain(e,['val']);const v=get(e,'val');result[key]=node==='u'&&v==='single'?true:node==='u'&&v==='none'?false:flag(v,true);}else result[key]=false;}
  const family=one(c,'family',false),charset=one(c,'charset',false),scheme=one(c,'scheme',false);
  if(family){plain(family,['val']);integer(get(family,'val'),0,14);}
  if(charset){plain(charset,['val']);integer(get(charset,'val'),0,255);}
  if(scheme){plain(scheme,['val']);const value=get(scheme,'val');requireProfile(['major','minor','none'].includes(value??''),'Unsupported font scheme');
    if(value!=='none'){const resolved=value==='major'?context.majorFont:context.minorFont;requireProfile(resolved,'Missing theme font scheme');result.fontFamily=resolved;}
  }
  const color=one(c,'color',false);if(color)result.color=readRgb(color,context);return result;}
function readRichFont(e:Element,context:ColorContext):SheetRichFont{
 attrs(e,[]);const children=nodes(e,['rFont','sz','b','i','u','color','family','scheme','charset']),style:SheetRichFont={};
 const family=one(children,'rFont',false),size=one(children,'sz',false);
 if(family){plain(family,['val']);const name=get(family,'val');requireProfile(name,'Missing rich font');style.fontFamily=name;}
 if(size){plain(size,['val']);style.fontSize=Math.round(decimal(get(size,'val'),.01,1638)*12700);}
 for(const [tag,key]of [['b','bold'],['i','italic'],['u','underline']] as const){const prop=one(children,tag,false);if(prop){plain(prop,['val']);const v=get(prop,'val');style[key]=tag==='u'&&v==='single'?true:tag==='u'&&v==='none'?false:flag(v,true);}}
 const color=one(children,'color',false);if(color)style.color=readRgb(color,context);
 for(const tag of ['family','charset']){const prop=one(children,tag,false);if(prop){plain(prop,['val']);integer(get(prop,'val'),0,tag==='family'?14:255);}}
 const scheme=one(children,'scheme',false);if(scheme){plain(scheme,['val']);const value=get(scheme,'val');requireProfile(['major','minor','none'].includes(value??''),'Unsupported rich font scheme');
   if(value!=='none'){const font=value==='major'?context.majorFont:context.minorFont;requireProfile(font,'Missing rich theme font');style.fontFamily=font;}
 }
 return style;
}
interface RichString {text:string;richText?:SheetRichRun[];phonetic?:SheetPhonetics}
function readRichString(e:Element,context:ColorContext,fonts:readonly TextStyle[]):RichString{
 attrs(e,[]);const all=nodes(e,['t','r','rPh','phoneticPr']),children=all.filter(n=>n.localName==='t'||n.localName==='r'),text=one(children,'t',false);
 const hints=all.filter(n=>n.localName==='rPh'),pr=one(all,'phoneticPr',false);
 const annotated=(value:RichString):RichString=>{
  if(!hints.length&&!pr)return value;
  requireProfile(pr&&hints.length>0&&hints.length<=256,'Phonetic annotation outside profile');
  plain(pr,['fontId','type','alignment']);
  const font=fonts[integer(get(pr,'fontId'),0,fonts.length-1)]!;
  const type=get(pr,'type') as SheetPhonetics['type'],alignment=get(pr,'alignment') as SheetPhonetics['alignment'];
  const runs=hints.map(h=>{attrs(h,['sb','eb']);return {start:integer(get(h,'sb'),0,value.text.length-1),end:integer(get(h,'eb'),1,value.text.length),text:decodeText(leaf(one(nodes(h,['t']),'t')!,['xml:space']))};});
  const phonetic:SheetPhonetics={runs,font:{...font,fontFamily:font.fontFamily!,fontSize:font.fontSize!},...(type===undefined?{}:{type}),...(alignment===undefined?{}:{alignment})};
  validateCell({value:{kind:'string',value:value.text,phonetic}});
  return {...value,phonetic};
 };
 if(text){requireProfile(children.length===1,'Mixed plain and rich string');return annotated({text:decodeText(leaf(text,['xml:space']))});}
 requireProfile(children.length>0&&children.length<=256,'Rich string run budget');
 let value='';const richText=children.map(r=>{
   attrs(r,[]);const items=nodes(r,['rPr','t']),font=one(items,'rPr',false),style=font?readRichFont(font,context):undefined;
   const text=decodeText(leaf(one(items,'t')!,['xml:space']));requireProfile(text.length>0,'Empty rich run outside profile');value+=text;requireProfile(value.length<=32767,'Rich text length budget');
   return {text,...(style?{style}:{})};
 });
 return annotated({text:value,richText});
}
function richXml(runs:readonly SheetRichRun[]):string{
 return '<is>'+runs.map(run=>{
  const s=run.style;
  const props=s?'<rPr>'+(s.fontFamily?'<rFont val="'+esc(s.fontFamily)+'"/>':'')+(s.fontSize?'<sz val="'+s.fontSize/12700+'"/>':'')+(['bold','italic','underline'] as const).map((key,i)=>s[key]===undefined?'':'<'+['b','i','u'][i]+' val="'+(key==='underline'?(s[key]?'single':'none'):Number(s[key]))+'"/>').join('')+(s.color?'<color rgb="'+rgb(s.color)+'"/>':'')+'</rPr>':'';
  return '<r>'+props+'<t xml:space="preserve">'+encodeText(run.text)+'</t></r>';
 }).join('')+'</is>';
}
const borderWidth:Readonly<Record<string,number>>={thin:9525,medium:25400,thick:38100};
const borderSides=['left','right','top','bottom'] as const;
const borderLines=new Set<CellBorderLine>(['hair','thin','medium','thick','dotted','dashed','mediumDashed','double','dashDot','mediumDashDot','dashDotDot','mediumDashDotDot','slantDashDot']);
type ImportedBorder=Pick<CellStyle,'border'|'borderEdges'|'diagonalBorder'>;
function borderXml(style:ImportedBorder):string{
 let edges=style.borderEdges;
 if(style.border){
  const line=Object.keys(borderWidth).find(k=>borderWidth[k]===style.border!.width);requireProfile(line,'Unsupported uniform border width');
  edges=Object.fromEntries(borderSides.map(side=>[side,{line:line as CellBorderLine,color:style.border!.color}]));
 }
 const diagonal=style.diagonalBorder;
 const edgeXml=(side:string,e:CellBorderEdge|undefined)=>e?'<'+side+' style="'+e.line+'"><color rgb="'+rgb(e.color)+'"/></'+side+'>':'<'+side+'/>';
 return '<border'+(diagonal?.up?' diagonalUp="1"':'')+(diagonal?.down?' diagonalDown="1"':'')+'>'+borderSides.map(side=>edgeXml(side,edges?.[side])).join('')+edgeXml('diagonal',diagonal)+'</border>';
}
function parseBorder(e:Element,context:ColorContext):ImportedBorder|undefined{
 attrs(e,['diagonalUp','diagonalDown','outline']);requireProfile(flag(get(e,'outline'),true),'Unsupported nonoutline border');
 const up=flag(get(e,'diagonalUp')),down=flag(get(e,'diagonalDown'));
 const children=nodes(e,['left','right','top','bottom','diagonal']);
 const edges:NonNullable<CellStyle['borderEdges']>={};
 for(const side of borderSides){
  const el=one(children,side,false);if(!el)continue;
  attrs(el,['style']);const kind=get(el,'style'),c=nodes(el,['color']);
  if(!kind||kind==='none'){requireProfile(!c.length,'Unexpected border color without line');continue;}
  requireProfile(borderLines.has(kind as CellBorderLine),'Unsupported border line');
  const sourceColor=one(c,'color',false),color=sourceColor?readRgb(sourceColor,context):hexColor('000000');
  edges[side]={line:kind as CellBorderLine,color};
 }
 const diag=one(children,'diagonal',false);let diagonalBorder:CellStyle['diagonalBorder'];
 if(diag){attrs(diag,['style']);const kind=get(diag,'style'),c=nodes(diag,['color']);
  if(!kind||kind==='none')requireProfile(!c.length&&!up&&!down,'Diagonal direction without a represented line');
  else{requireProfile((up||down)&&borderLines.has(kind as CellBorderLine),'Unsupported diagonal line or direction');const sourceColor=one(c,'color',false);diagonalBorder={line:kind as CellBorderLine,color:sourceColor?readRgb(sourceColor,context):hexColor('000000'),...(up?{up:true}:{}),...(down?{down:true}:{})};}
 }else requireProfile(!up&&!down,'Missing diagonal border element');
 const extra=diagonalBorder?{diagonalBorder}:{};const keys=Object.keys(edges) as CellBorderSide[];if(!keys.length)return diagonalBorder?extra:undefined;
 const first=edges[keys[0]!]!;
 if(keys.length===4&&borderWidth[first.line]&&keys.every(side=>same(edges[side],first)))return {border:{width:borderWidth[first.line]!,color:first.color},...extra};
 return {borderEdges:edges,...extra};
}
function readDxf(e:Element,context:ColorContext):ConditionalCellStyle{
 attrs(e,[]);const c=nodes(e,['font','fill']),style:ConditionalCellStyle={};
 const font=one(c,'font',false);if(font){attrs(font,[]);const children=nodes(font,['b','i','u','color']);
  for(const [node,key]of [['b','bold'],['i','italic'],['u','underline']] as const){const el=one(children,node,false);if(el){plain(el,['val']);const v=get(el,'val');style[key]=node==='u'&&v==='single'?true:node==='u'&&v==='none'?false:flag(v,true);}}
  const col=one(children,'color',false);if(col)style.color=readRgb(col,context);
 }
 const fill=one(c,'fill',false);if(fill){attrs(fill,[]);const pat=one(nodes(fill,['patternFill']),'patternFill')!;attrs(pat,['patternType']);const colors=nodes(pat,['fgColor','bgColor']),fg=one(colors,'fgColor',false),bg=one(colors,'bgColor',false),kind=get(pat,'patternType');
  requireProfile(kind==='solid'&&fg||!kind&&bg&&!fg,'Conditional/differential fill outside profile');
  if(kind==='solid'&&bg){const c=readRgb(bg,context);requireProfile(c.kind==='rgba','Invalid background');}
  style.fill=readRgb((kind==='solid'?fg:bg)!,context);
 }
 requireProfile(Object.keys(style).length,'Conditional/differential empty style');return style;
}
function dxfXml(style:Readonly<ConditionalCellStyle>):string{
 const font=(['bold','italic','underline'] as const).map((key,i)=>style[key]===undefined?'':'<'+['b','i','u'][i]+' val="'+Number(style[key])+'"/>').join('')+(style.color?'<color rgb="'+rgb(style.color)+'"/>':'');
 return '<dxf>'+(font?'<font>'+font+'</font>':'')+(style.fill?'<fill><patternFill><bgColor rgb="'+rgb(style.fill)+'"/></patternFill></fill>':'')+'</dxf>';
}
function conditionalRange(value:string){
 if(value.includes(':'))return range(value);
 const [row,column]=coordinate(value);return {row,column,rowCount:1,columnCount:1};
}
function ruleXml(rule:DeepReadonly<SheetConditionalRule>,dxfId:(style:DeepReadonly<ConditionalCellStyle>)=>number):string{
 const refs=rule.ranges.map(arrayRef).join(' '),type=rule.type??'cellIs';
 const attrs=' type="'+type+'" priority="'+rule.priority+'"'+(rule.stopIfTrue?' stopIfTrue="1"':'')+('style'in rule?' dxfId="'+dxfId(rule.style)+'"':'');
 const form=(v:string)=>'<formula>'+esc(v)+'</formula>';
 const stops=(thresholds:readonly DeepReadonly<ConditionalThreshold>[])=>thresholds.map(t=>'<cfvo type="'+t.type+'"'+(t.value!==undefined?' val="'+t.value+'"':'')+(t.inclusive===false?' gte="0"':'')+'/>').join('');
 let extra='',body='';
 if(rule.type===undefined||rule.type==='cellIs'){extra=' operator="'+rule.operator+'"';body=rule.values.map(v=>form(String(v))).join('');}
 else if(rule.type==='expression')body=form(formulaToXlsx(rule.formula).slice(1));
 else if(rule.type==='top10')extra=' rank="'+rule.rank+'" bottom="'+Number(rule.bottom)+'" percent="'+Number(rule.percent)+'"';
 else if(rule.type==='colorScale')body='<colorScale>'+stops(rule.thresholds)+rule.colors.map(c=>'<color rgb="'+rgb(c)+'"/>').join('')+'</colorScale>';
 else if(rule.type==='dataBar')body='<dataBar minLength="'+rule.minLength+'" maxLength="'+rule.maxLength+'" showValue="'+Number(rule.showValue)+'">'+stops(rule.thresholds)+'<color rgb="'+rgb(rule.color)+'"/></dataBar>';
 else if(rule.type==='iconSet')body='<iconSet iconSet="'+rule.iconSet+'" reverse="'+Number(rule.reverse)+'" showValue="'+Number(rule.showValue)+'">'+stops(rule.thresholds)+'</iconSet>';
 return '<conditionalFormatting sqref="'+refs+'"><cfRule'+attrs+extra+(body?'>'+body+'</cfRule>':'/>')+'</conditionalFormatting>';
}
function readConditionalRules(elements:Element[],styles:ConditionalCellStyle[],context:ColorContext):SheetConditionalRule[]{
 const rules:SheetConditionalRule[]=[];
 const thresholds=(elements:Element[],icons=false):ConditionalThreshold[]=>elements.filter(e=>e.localName==='cfvo').map(e=>{
  plain(e,['type','val','gte']);const type=get(e,'type'),val=get(e,'val');
  requireProfile(['min','max','num','percent','percentile'].includes(type??''),'Conditional formula threshold outside profile');
  const extrema=type==='min'||type==='max';
  // Native producers may use a redundant zero for min/max. Preserve source
  // XML on no-op and canonicalize only the semantic extrema on edits.
  requireProfile(!extrema||val===undefined||decimal(val)===0,'Unexpected conditional extrema operand');
  const inclusive=flag(get(e,'gte'),true);requireProfile(icons||inclusive,'Strict threshold outside icon profile');
  return {type:type as ConditionalThreshold['type'],...extrema?{}:{value:decimal(val)},...!inclusive?{inclusive:false}:{}};
 });
 for(const group of elements.filter(e=>e.localName==='conditionalFormatting')){
  attrs(group,['sqref']);const refs=get(group,'sqref');requireProfile(refs&&refs.length<=65536,'Conditional range budget');
  const ranges=refs.trim().split(/\s+/).map(conditionalRange);
  for(const e of nodes(group,['cfRule'])){
   const type=get(e,'type'),base={ranges,priority:integer(get(e,'priority'),1,2147483647),...(flag(get(e,'stopIfTrue'))?{stopIfTrue:true}:{})};
   const common=['type','priority','stopIfTrue'],style=()=>styles[integer(get(e,'dxfId'),0,styles.length-1)]!;
   let rule:SheetConditionalRule;
   if(type==='cellIs'){
    attrs(e,[...common,'dxfId','operator']);const op=get(e,'operator');
    requireProfile(['equal','notEqual','lessThan','lessThanOrEqual','greaterThan','greaterThanOrEqual','between','notBetween'].includes(op??''),'Unsupported conditional comparison');
    rule={...base,operator:op as NumericConditionalRule['operator'],values:nodes(e,['formula']).map(v=>decimal(leaf(v).trim())),style:style()};
   }else if(type==='expression'){
    attrs(e,[...common,'dxfId']);const f=one(nodes(e,['formula']),'formula')!;
    rule={...base,type,formula:formulaFromXlsx('='+leaf(f).replace(/^=/,'')),style:style()};
   }else if(type==='duplicateValues'||type==='uniqueValues'){
    plain(e,[...common,'dxfId']);rule={...base,type,style:style()};
   }else if(type==='top10'){
    plain(e,[...common,'dxfId','rank','bottom','percent']);rule={...base,type,rank:integer(get(e,'rank')??'10',1,1000),bottom:flag(get(e,'bottom')),percent:flag(get(e,'percent')),style:style()};
   }else if(type==='colorScale'){
    attrs(e,common);const el=one(nodes(e,['colorScale']),'colorScale')!;attrs(el,[]);const children=nodes(el,['cfvo','color']);
    rule={...base,type,thresholds:thresholds(children),colors:children.filter(e=>e.localName==='color').map(c=>readRgb(c,context))};
   }else if(type==='dataBar'){
    attrs(e,common);const el=one(nodes(e,['dataBar']),'dataBar')!;attrs(el,['minLength','maxLength','showValue']);const children=nodes(el,['cfvo','color']);
    rule={...base,type,thresholds:thresholds(children),color:readRgb(one(children,'color')!,context),minLength:integer(get(el,'minLength')??'10',0,100),maxLength:integer(get(el,'maxLength')??'90',0,100),showValue:flag(get(el,'showValue'),true)};
   }else if(type==='iconSet'){
    attrs(e,common);const el=one(nodes(e,['iconSet']),'iconSet')!;attrs(el,['iconSet','showValue','reverse','percent']);const iconSet=(get(el,'iconSet')??'3TrafficLights1') as ConditionalIconSet;
    requireProfile(CONDITIONAL_ICON_SETS.includes(iconSet),'Unsupported icon set');
    // The threshold types are authoritative; non-default legacy percent flag
    // is not admitted without independently verified semantics.
    requireProfile(flag(get(el,'percent'),true),'Nondefault icon percent mode outside profile');
    rule={...base,type,thresholds:thresholds(nodes(el,['cfvo']),true),iconSet,reverse:flag(get(el,'reverse')),showValue:flag(get(el,'showValue'),true)};
   }else throw new OfficeError('unsupported','Conditional rule outside editable profile');
   rules.push(rule);requireProfile(rules.length<=256,'Conditional rule budget');
  }
 }
 return rules.sort((a,b)=>a.priority-b.priority);
}
function validationsXml(rules:readonly DeepReadonly<SheetValidationRule>[]):string{
 if(!rules.length)return '';
 const attributes=(d:DeepReadonly<SheetValidationRule>)=>{
  const fields:Record<string,string>={type:d.type,sqref:d.ranges.map(arrayRef).join(' '),allowBlank:String(Number(d.allowBlank)),showDropDown:String(Number(!d.showDropdown&&d.type==='list')),showInputMessage:String(Number(d.showInputMessage)),showErrorMessage:String(Number(d.showErrorMessage)),errorStyle:d.errorStyle};
  if(d.operator)fields.operator=d.operator;
  for(const key of ['promptTitle','prompt','errorTitle','error'] as const)if(d[key]!==undefined)fields[key]=d[key]!;
  return Object.entries(fields).map(([key,value])=>' '+key+'="'+esc(value).replace(/\n/g,'&#10;').replace(/\t/g,'&#9;')+'"').join('');
 };
 return '<dataValidations count="'+rules.length+'">'+rules.map(d=>'<dataValidation'+attributes(d)+'><formula1>'+esc(formulaToXlsx(d.formula1).slice(1))+'</formula1>'+(d.formula2?'<formula2>'+esc(formulaToXlsx(d.formula2).slice(1))+'</formula2>':'')+'</dataValidation>').join('')+'</dataValidations>';
}
function readValidations(elements:Element[]):SheetValidationRule[]{
 const group=one(elements,'dataValidations',false);if(!group)return [];
 attrs(group,['count','disablePrompts','xWindow','yWindow']);requireProfile(!flag(get(group,'disablePrompts')),'Disabled validation prompts outside profile');
 for(const key of ['xWindow','yWindow'])if(get(group,key)!==undefined)integer(get(group,key),0,2147483647);
 const rules=nodes(group,['dataValidation']).map(e=>{
  attrs(e,['type','operator','sqref','allowBlank','showDropDown','showInputMessage','showErrorMessage','errorStyle','promptTitle','prompt','errorTitle','error']);
  const type=get(e,'type');requireProfile(type&&['whole','decimal','list','date','time','textLength','custom'].includes(type),'Unsupported validation type');
  const refs=get(e,'sqref');requireProfile(refs&&refs.length<=65536,'Invalid validation range');
  const ranges=refs.trim().split(/\s+/).map(conditionalRange),children=nodes(e,['formula1','formula2']);
  const f1=one(children,'formula1')!,f2=one(children,'formula2',false);
  const comparison=type!=='list'&&type!=='custom',operator=get(e,'operator');
  requireProfile(comparison||operator===undefined||operator==='between','Unexpected validation operator');
  const source=(n:Element)=>formulaFromXlsx('='+leaf(n).replace(/^=/,''));
  const d:SheetValidationRule={type:type as SheetValidationRule['type'],ranges,...comparison?{operator:(operator??'between') as SheetValidationRule['operator']}:{},formula1:source(f1),...f2?{formula2:source(f2)}:{},allowBlank:flag(get(e,'allowBlank')),showDropdown:type==='list'&&!flag(get(e,'showDropDown')),showInputMessage:flag(get(e,'showInputMessage')),showErrorMessage:flag(get(e,'showErrorMessage')),errorStyle:(get(e,'errorStyle')??'stop') as SheetValidationRule['errorStyle']};
  for(const key of ['promptTitle','prompt','errorTitle','error'] as const){const value=get(e,key);if(value!==undefined)d[key]=value;}
  return d;
 });
 requireProfile(rules.length<=256&&(get(group,'count')===undefined||integer(get(group,'count'),0,256)===rules.length),'Invalid validation count');
 return rules;
}
const prohibitedSheetActions=['formatCells','formatRows','formatColumns','insertColumns','insertRows','insertHyperlinks','deleteColumns','deleteRows','sort','autoFilter','pivotTables'];
function protectionHash(value:string|undefined):string|undefined{
 if(value===undefined)return undefined;requireProfile(/^[0-9A-Fa-f]{1,4}$/.test(value),'Unsupported protection verifier');return value.toUpperCase().padStart(4,'0');
}
function workbookProtectionXml(p:DeepReadonly<WorkbookProtection>|undefined):string{
 return p?'<workbookProtection lockStructure="1"'+(p.passwordHash?' workbookPassword="'+p.passwordHash+'"':'')+'/>':'';
}
function readWorkbookProtection(e:Element):WorkbookProtection|undefined{
 plain(e,['lockStructure','lockWindows','lockRevision','workbookPassword']);
 requireProfile(!flag(get(e,'lockWindows'))&&!flag(get(e,'lockRevision')),'Window/revision protection outside profile');
 if(!flag(get(e,'lockStructure'))){requireProfile(get(e,'workbookPassword')===undefined,'Inactive password protection');return undefined;}
 const hash=protectionHash(get(e,'workbookPassword'));return hash?{passwordHash:hash}:{};
}
function sheetProtectionXml(p:DeepReadonly<SheetProtection>|undefined):string{
 if(!p)return '';
 const protection='<sheetProtection sheet="1" objects="'+Number(!p.objectsUnprotected)+'" scenarios="'+Number(!p.scenariosUnprotected)+'"'+(p.passwordHash?' password="'+p.passwordHash+'"':'')+prohibitedSheetActions.map(k=>' '+k+'="1"').join('')+' selectLockedCells="0" selectUnlockedCells="0"/>';
 return protection+(p.editableRanges?.length?'<protectedRanges>'+p.editableRanges.map(r=>'<protectedRange name="'+esc(r.name)+'" sqref="'+arrayRef(r.range)+'"/>').join('')+'</protectedRanges>':'');
}
function readSheetProtection(elements:Element[]):SheetProtection|undefined{
 const p=one(elements,'sheetProtection',false),ranges=one(elements,'protectedRanges',false);
 if(!p){requireProfile(!ranges,'Edit ranges without sheet protection');return undefined;}
 plain(p,['sheet','objects','scenarios','password','selectLockedCells','selectUnlockedCells',...prohibitedSheetActions]);
 requireProfile(flag(get(p,'sheet'))&&!flag(get(p,'selectLockedCells'))&&!flag(get(p,'selectUnlockedCells')),'Inactive or selection-restricted sheet protection outside profile');
 for(const k of prohibitedSheetActions)requireProfile(flag(get(p,k),true),'Custom worksheet protection permission outside profile');
 const hash=protectionHash(get(p,'password')),out:SheetProtection={...hash?{passwordHash:hash}:{},...!flag(get(p,'objects'))?{objectsUnprotected:true}:{},...!flag(get(p,'scenarios'))?{scenariosUnprotected:true}:{}};
 if(ranges){attrs(ranges,[]);const entries=nodes(ranges,['protectedRange']);requireProfile(entries.length>0&&entries.length<=128,'Unsupported protected-range count');
  out.editableRanges=entries.map(e=>{plain(e,['name','sqref']);const name=get(e,'name'),sqref=get(e,'sqref');requireProfile(name&&sqref&&!/\s/.test(sqref),'Unsupported edit-range address or name');return {name,range:arrayRange(sqref)};});}
 return out;
}
function styleWriter(document:WorkbookSnapshot){
  styleCheck(document.defaultTextStyle,true);requireProfile(Object.keys(document.resources).length===0&&Object.keys(document.styles).length===0,'Named styles or resources outside profile');
  const defaultFont={fontFamily:'Arial',fontSize:139700,...document.defaultTextStyle};const fonts=[fontXml(defaultFont)],fills=['<fill><patternFill patternType="none"/></fill>','<fill><patternFill patternType="gray125"/></fill>'],borders=['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const formats=new Map<string,number>(),xfs=['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'],parentXfs=['<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'],namedNames=['Normal'];
  const ids=new Map<string,number>(),dxfs:string[]=[];
  const dxfId=(s:Readonly<ConditionalCellStyle>)=>dedup(dxfs,dxfXml(s));
  const dedup=(a:string[],v:string)=>{let i=a.indexOf(v);if(i<0){i=a.length;a.push(v);}return i;};
  const makeXf=(cell:Pick<Cell,'style'|'numberFormat'|'protection'>,parent:number|undefined)=>{
    const direct=cell.style??{};styleCheck(direct);
    const format=cell.numberFormat??'General';
    let numId=Number(Object.keys(builtins).find(k=>builtins[Number(k)]===format));
    if(!Number.isFinite(numId)){if(!formats.has(format))formats.set(format,164+formats.size);numId=formats.get(format)!;}
    const font:TextStyle={...defaultFont};for(const key of FONT_KEYS){const value=direct[key];if(value!==undefined)Object.assign(font,{[key]:value});}
    const fi=dedup(fonts,fontXml(font)),fill=direct.fill?dedup(fills,'<fill><patternFill patternType="solid"><fgColor rgb="'+rgb(direct.fill)+'"/><bgColor indexed="64"/></patternFill></fill>'):0;
    const border=direct.border||direct.borderEdges||direct.diagonalBorder?dedup(borders,borderXml(direct)):0;
    const horizontal=direct.alignment?({start:'left',center:'center',end:'right',justify:'justify'} as const)[direct.alignment]:undefined;
    const vertical=direct.verticalAlignment;
    const alignment=(horizontal||vertical||direct.wrapText!==undefined)?'<alignment'+(horizontal?' horizontal="'+horizontal+'"':'')+(vertical?' vertical="'+vertical+'"':'')+(direct.wrapText!==undefined?' wrapText="'+Number(direct.wrapText)+'"':'')+'/>':'';
    const protection=cell.protection?'<protection locked="'+Number(cell.protection.locked!==false)+'" hidden="'+Number(cell.protection.hidden===true)+'"/>':'';
    return '<xf numFmtId="'+numId+'" fontId="'+fi+'" fillId="'+fill+'" borderId="'+border+'"'+(parent===undefined?'':' xfId="'+parent+'" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"')+(alignment&&parent!==undefined?' applyAlignment="1"':'')+(protection?' applyProtection="1"':'')+(alignment||protection?'>'+alignment+protection+'</xf>':'/>');
  };
  for(const definition of document.namedCellStyles??[]){
    // Named alignment inheritance requires explicit semantics in the model.
    requireProfile(!definition.style?.alignment&&!definition.style?.verticalAlignment&&definition.style?.wrapText===undefined,'Named parent alignment outside profile');
    parentXfs.push(makeXf(definition,undefined));namedNames.push(definition.name);
  }
  const styleId=(cell:WorkbookSnapshot['sheets'][number]['cells'][string])=>{
    requireProfile(!cell.styleId,'Generic named cell style outside profile');
    const parent=cell.namedStyle?namedNames.indexOf(cell.namedStyle):0;requireProfile(parent>=0,'Unknown named cell style');
    if(parent===0&&!cell.protection&&!Object.keys(cell.style??{}).length&&(cell.numberFormat??'General')==='General')return 0;
    const xf=makeXf(cell,parent);
    let id=ids.get(xf);if(id===undefined){id=xfs.length;xfs.push(xf);ids.set(xf,id);}requireProfile(xfs.length<=64000&&formats.size<=1000,'Style budget exceeded');return id;
  };
  const phoneticFontId=(font:TextStyle)=>{styleCheck(font,true);const id=dedup(fonts,fontXml(font));requireProfile(fonts.length<=64000,'Phonetic font budget exceeded');return id;};
  const xml=()=>DECL+'<styleSheet xmlns="'+NS+'">'+(formats.size?'<numFmts count="'+formats.size+'">'+[...formats].map(([f,id])=>'<numFmt numFmtId="'+id+'" formatCode="'+esc(f)+'"/>').join('')+'</numFmts>':'')+
    '<fonts count="'+fonts.length+'">'+fonts.join('')+'</fonts><fills count="'+fills.length+'">'+fills.join('')+'</fills><borders count="'+borders.length+'">'+borders.join('')+'</borders><cellStyleXfs count="'+parentXfs.length+'">'+parentXfs.join('')+'</cellStyleXfs><cellXfs count="'+xfs.length+'">'+xfs.join('')+'</cellXfs><cellStyles count="'+namedNames.length+'">'+namedNames.map((name,i)=>'<cellStyle name="'+esc(name)+'" xfId="'+i+'"'+(i===0?' builtinId="0"':'')+'/>').join('')+'</cellStyles>'+(dxfs.length?'<dxfs count="'+dxfs.length+'">'+dxfs.join('')+'</dxfs>':'')+'</styleSheet>';
  return {styleId,dxfId,phoneticFontId,xml};
}
interface ImportedStyle {style?:CellStyle;numberFormat?:string;namedStyle?:string;protection?:CellProtection}
function readStyles(bytes:Uint8Array,options:ContainerOptions,theme:ColorContext={}):{font:TextStyle;fonts:TextStyle[];styles:ImportedStyle[];dxfs:ConditionalCellStyle[];named:SheetNamedStyle[];namedIds:Map<string,number>;context:ColorContext}{
  const top=root(bytes,'styleSheet',options);attrs(top,[]);const items=nodes(top,['numFmts','fonts','fills','borders','cellStyleXfs','cellXfs','cellStyles','dxfs','tableStyles','colors']);
  const counted=(name:string,child:string,required=true)=>{const e=one(items,name,required);if(!e)return [];attrs(e,['count']);const list=nodes(e,[child]);requireProfile(integer(get(e,'count'),0,64000)===list.length,'Style count mismatch');return list;};
  const context:ColorContext={...theme};

  const tables=one(items,'tableStyles',false);if(tables){attrs(tables,['count','defaultTableStyle','defaultPivotStyle']);requireProfile(!nodes(tables,[]).length&&integer(get(tables,'count')??'0',0,0)===0,'Custom table style outside profile');}
  const colors=one(items,'colors',false);if(colors){
    attrs(colors,[]);const indexed=one(nodes(colors,['indexedColors']),'indexedColors',false);
    if(indexed){attrs(indexed,[]);const entries=nodes(indexed,['rgbColor']);requireProfile(entries.length<=64,'Indexed palette budget');context.indexed=entries.map(e=>{plain(e,['rgb']);return readArgb(get(e,'rgb'));});}
  }
  const formats=new Map(Object.entries(builtins).map(([i,f])=>[Number(i),f]));
  for(const e of counted('numFmts','numFmt',false)){plain(e,['numFmtId','formatCode']);const id=integer(get(e,'numFmtId'),164,65535);requireProfile(!formats.has(id)&&get(e,'formatCode')!==undefined,'Duplicate or missing custom format');formats.set(id,get(e,'formatCode')!);}
  const fonts=counted('fonts','font').map(e=>readFont(e,context));requireProfile(fonts.length>0,'Missing default font');
  // A nondefault font without a color means automatic text color,
  // not inheritance of a custom default font color. Normalize the
  // implicit black only when a base color would otherwise leak in.
  if(fonts[0]!.color)for(const f of fonts.slice(1))if(!f.color)f.color=hexColor('000000');
  const fills=counted('fills','fill').map(e=>{attrs(e,[]);const p=one(nodes(e,['patternFill']),'patternFill')!;attrs(p,['patternType']);const c=nodes(p,['fgColor','bgColor']),kind=get(p,'patternType')??'none';
    if(kind==='none'||kind==='gray125'){requireProfile(!c.length,'Unsupported fill colors');return undefined;}requireProfile(kind==='solid','Unsupported fill pattern');const bg=one(c,'bgColor',false);if(bg){attrs(bg,['indexed','rgb','theme','tint','auto']);requireProfile(!childElements(bg).length,'Invalid fill background');}return readRgb(one(c,'fgColor')!,context);});
  requireProfile(fills.length>=2&&!fills[0]&&!fills[1],'Missing default/reserved fills');
  const borders=counted('borders','border').map(e=>parseBorder(e,context));requireProfile(borders.length>0&&!borders[0],'Missing default border');
  const styleXfs=counted('cellStyleXfs','xf');requireProfile(styleXfs.length>=1&&styleXfs.length<=129,'Named style budget');
  const parents=styleXfs.map((e,i)=>{
    plain(e,['numFmtId','fontId','fillId','borderId']);
    const numId=integer(get(e,'numFmtId'),0,65535),fi=integer(get(e,'fontId'),0,fonts.length-1),fill=integer(get(e,'fillId'),0,fills.length-1),border=integer(get(e,'borderId'),0,borders.length-1);
    requireProfile(formats.has(numId),'Unsupported named style number format');
    if(i===0)requireProfile(!numId&&!fi&&!fill&&!border,'Nondefault Normal style');
    const style:CellStyle={};if(fi&&!same(fonts[fi],fonts[0]))Object.assign(style,fonts[fi]);if(fills[fill])style.fill=fills[fill];if(borders[border])Object.assign(style,borders[border]);
    return {...(Object.keys(style).length?{style}:{}),...(numId?{numberFormat:formats.get(numId)!}:{})};
  });
  const named=counted('cellStyles','cellStyle');requireProfile(named.length===parents.length,'Unreferenced named style parent');
  const namedIds=new Map<string,number>(),byParent=new Map<number,string>(),names=new Set<string>();
  for(const e of named){
    plain(e,['name','xfId','builtinId','hidden']);requireProfile(!flag(get(e,'hidden')),'Hidden named style');
    const name=get(e,'name'),index=integer(get(e,'xfId'),0,parents.length-1);
    requireProfile(name&&name.length<=255&&!byParent.has(index)&&!names.has(name.toLowerCase()),'Invalid named style identity');
    requireProfile(index===0?name==='Normal'&&get(e,'builtinId')==='0':name.toLowerCase()!=='normal'&&get(e,'builtinId')===undefined,'Unsupported built-in named style');
    names.add(name.toLowerCase());byParent.set(index,name);namedIds.set(name,index);
  }
  const definitions:SheetNamedStyle[]=parents.slice(1).map((style,i)=>({name:byParent.get(i+1)!,...style}));
  const styles=counted('cellXfs','xf').map((e,i)=>{attrs(e,['numFmtId','fontId','fillId','borderId','xfId','applyNumberFormat','applyFont','applyFill','applyBorder','applyAlignment','pivotButton','quotePrefix','applyProtection']);
    const numId=integer(get(e,'numFmtId'),0,65535),fi=integer(get(e,'fontId'),0,fonts.length-1),fill=integer(get(e,'fillId'),0,fills.length-1),border=integer(get(e,'borderId'),0,borders.length-1);
    const parent=integer(get(e,'xfId')??'0',0,parents.length-1);requireProfile(formats.has(numId),'Unsupported cell number format');
    requireProfile(!flag(get(e,'pivotButton'))&&!flag(get(e,'quotePrefix')),'Unsupported pivot or quote flag');
    for(const key of ['applyNumberFormat','applyFont','applyFill','applyBorder','applyAlignment'])if(get(e,key)!==undefined)requireProfile(flag(get(e,key)),'Disabled style property unsupported');
    const style:CellStyle={};if(fi!==0&&!same(fonts[fi],fonts[0]))Object.assign(style,fonts[fi]);if(fills[fill])style.fill=fills[fill];if(borders[border])Object.assign(style,borders[border]);
    const xfChildren=nodes(e,['alignment','protection']),a=one(xfChildren,'alignment',false);if(a){plain(a,['horizontal','vertical','wrapText','textRotation','indent','relativeIndent','shrinkToFit','justifyLastLine','readingOrder']);requireProfile((get(a,'textRotation')??'0')==='0'&&(get(a,'indent')??'0')==='0'&&(get(a,'relativeIndent')??'0')==='0'&&!flag(get(a,'shrinkToFit'))&&!flag(get(a,'justifyLastLine'))&&(get(a,'readingOrder')??'0')==='0','Unsupported active alignment');const h=get(a,'horizontal'),v=get(a,'vertical');if(h&&h!=='general'){requireProfile(['left','center','right','justify'].includes(h),'Unsupported horizontal alignment');style.alignment=({left:'start',right:'end',center:'center',justify:'justify'} as const)[h as 'left'|'right'|'center'|'justify'];}if(v){requireProfile(['top','center','bottom'].includes(v),'Unsupported vertical alignment');style.verticalAlignment=v as CellStyle['verticalAlignment'];}if(get(a,'wrapText')!==undefined)style.wrapText=flag(get(a,'wrapText'));}
    const p=one(xfChildren,'protection',false);let protection:CellProtection|undefined;
    if(p){plain(p,['locked','hidden']);requireProfile(flag(get(e,'applyProtection'),true),'Disabled cell protection override');const state:CellProtection={...!flag(get(p,'locked'),true)?{locked:false}:{},...flag(get(p,'hidden'))?{hidden:true}:{}};if(Object.keys(state).length)protection=state;}
    else requireProfile(!flag(get(e,'applyProtection')),'Missing cell protection override');
    if(i===0)requireProfile(parent===0&&fi===0&&fill===0&&border===0&&numId===0&&!a&&!protection,'Nondefault base cell style');
    return {...(Object.keys(style).length?{style}:{}),...(numId?{numberFormat:formats.get(numId)!}:{}),...(parent?{namedStyle:byParent.get(parent)!}:{}),...protection?{protection}:{}};});
  requireProfile(styles.length>0,'Missing cell styles');const dxfs=counted('dxfs','dxf',false).map(e=>readDxf(e,context));return {font:fonts[0],fonts,styles,dxfs,named:definitions,namedIds,context};
}
function scalarXml(v:CalculatedValue):{type:string;body:string}{switch(v.kind){case 'blank':return {type:'',body:''};case 'string':return {type:' t="inlineStr"',body:'<is><t xml:space="preserve">'+encodeText(v.value)+'</t></is>'};case 'number':return {type:'',body:'<v>'+v.value+'</v>'};case 'boolean':return {type:' t="b"',body:'<v>'+Number(v.value)+'</v>'};case 'error':return {type:' t="e"',body:'<v>'+esc(v.value)+'</v>'};}}
export function writeSheetsXlsx(input:WorkbookSnapshot,retainedArrayAnchors:ReadonlySet<string>=new Set()):Uint8Array{
  const document=validateDocument(input);requireProfile(document.kind==='sheets','Expected workbook');requireProfile(document.sheets.length<=128,'Sheet budget exceeded');
  validateDataValidationProfile(document);validateConditionalProfile(document);validatePivotProfile(document);
  const style=styleWriter(document),calculation=new WorkbookCalculator().calculate(document,{maxSteps:5_000_000});
  const parts:Record<string,Uint8Array>={},encoder=new TextEncoder(),put=(path:string,value:string)=>{parts[path]=encoder.encode(value);};
  const sheets:string[]=[],rels:string[]=[],types:string[]=[],chartParts=new Map<string,Uint8Array>();
  let chartIndex=0,tableIndex=0,pivotPartIndex=0,pivotCacheIndex=0,hasDynamicArrays=false,outputCount=0;
  const pivotCaches:{cacheId:number;workbookRelId:string}[]=[];
  const derived=new Map<string,Map<string,CalculatedValue>>();
  for(const result of calculation.cells.values())if(result.spill&&(result.spill.rowOffset||result.spill.columnOffset)&&result.value){const spill=result.spill,values=derived.get(spill.anchor.sheetId)??new Map<string,CalculatedValue>();values.set((spill.anchor.row+spill.rowOffset)+':'+(spill.anchor.column+spill.columnOffset),result.value);derived.set(spill.anchor.sheetId,values);}
  for(const [i,sheet] of document.sheets.entries()){
    const id=i+1,path='xl/worksheets/sheet'+id+'.xml';sheets.push('<sheet name="'+esc(sheet.name)+'" sheetId="'+id+'" r:id="rId'+id+'"/>');rels.push('<Relationship Id="rId'+id+'" Type="'+REL+'/worksheet" Target="worksheets/sheet'+id+'.xml"/>');types.push('<Override PartName="/'+path+'" ContentType="'+CT+'worksheet+xml"/>');
    const rows=new Map<number,{col:number;xml:string}[]>();
    const outputCells=new Map(Object.entries(sheet.cells)),spillValues=derived.get(sheet.id)??new Map<string,CalculatedValue>();
    for(const [key,value]of spillValues)outputCells.set(key,{...sheet.cells[key],value});
    requireProfile((outputCount+=outputCells.size)<=100000,'Cell and spill cache budget exceeded');
    for(const [key,cell] of outputCells){
      const [r,c]=key.split(':').map(Number);const sid=style.styleId(cell),styleAttr=sid?' s="'+sid+'"':'';let metadata='';
      let v:{type:string;body:string};
      if(cell.value.kind==='formula'){const ast=parseFormula(cell.value.source);requireProfile(formulaIsSupported(ast,visibleDefinedNames(document,sheet.id)),'Unknown formula prevents semantic save');const result=calculation.get(sheet.id,r,c);requireProfile(result.state==='valid'||result.state==='error','Formula not calculated');const cache=result.value;requireProfile(cache,'Missing formula result');const scalar=cache.kind==='string'?{type:' t="str"',body:'<v>'+encodeText(cache.value)+'</v>'}:scalarXml(cache);const dynamic=!!(result.array||result.dynamicArray||retainedArrayAnchors.has(calculationKey(sheet.id,r,c)));if(dynamic){hasDynamicArrays=true;metadata=' cm="1"';}const ref=result.array?arrayRef({row:r,column:c,rowCount:result.array.rows,columnCount:result.array.columns}):address(r,c);v={type:scalar.type,body:'<f'+(dynamic?' t="array" ref="'+ref+'"':'')+'>'+esc(formulaToXlsx(cell.value.source).slice(1))+'</f>'+scalar.body};}
      else{
       v=cell.richText?{type:' t="inlineStr"',body:richXml(cell.richText)}:scalarXml(cell.value);
       if(cell.value.kind==='string'&&cell.value.phonetic){
        const p=cell.value.phonetic,fi=style.phoneticFontId(p.font);
        const hints=p.runs.map(r=>'<rPh sb="'+r.start+'" eb="'+r.end+'"><t xml:space="preserve">'+encodeText(r.text)+'</t></rPh>').join('');
        const pr='<phoneticPr fontId="'+fi+'"'+(p.type?' type="'+p.type+'"':'')+(p.alignment?' alignment="'+p.alignment+'"':'')+'/>';
        v.body=v.body.slice(0,-5)+hints+pr+'</is>';
       }
      }
      const row=rows.get(r)??[];row.push({col:c,xml:'<c r="'+address(r,c)+'"'+styleAttr+metadata+v.type+'>'+v.body+'</c>'});rows.set(r,row);
    }
    const hidden=filterHidden(document,sheet);
    for(const r of [...Object.keys(sheet.rows).map(Number),...hidden])if(!rows.has(r))rows.set(r,[]);
    const rowXml=[...rows].sort((a,b)=>a[0]-b[0]).map(([r,c])=>{const d=sheet.rows[String(r)];return '<row r="'+r+'"'+(d?.height!==undefined?' ht="'+d.height/12700+'" customHeight="1"':'')+(d?.hidden||hidden.has(r)?' hidden="1"':'')+'>'+c.sort((a,b)=>a.col-b.col).map(x=>x.xml).join('')+'</row>';}).join('');
    const colXml=Object.entries(sheet.columns).sort((a,b)=>Number(a[0])-Number(b[0])).map(([c,d])=>'<col min="'+c+'" max="'+c+'"'+(d.width!==undefined?' width="'+d.width/(9525*7)+'" customWidth="1"':'')+(d.hidden?' hidden="1"':'')+'/>').join('');
    const fr=sheet.view?.frozenRows??0,fc=sheet.view?.frozenColumns??0;
    const view='<sheetViews><sheetView workbookViewId="0"'+(sheet.view?.rightToLeft?' rightToLeft="1"':'')+(sheet.view?.showGridLines===false?' showGridLines="0"':'')+'>'+((fr||fc)?'<pane'+(fc?' xSplit="'+fc+'"':'')+(fr?' ySplit="'+fr+'"':'')+' topLeftCell="'+address(fr+1,fc+1)+'" activePane="'+(fr&&fc?'bottomRight':fr?'bottomLeft':'topRight')+'" state="frozen"/>':'')+'</sheetView></sheetViews>';
    const merge=sheet.merges.length?'<mergeCells count="'+sheet.merges.length+'">'+sheet.merges.map(m=>'<mergeCell ref="'+address(m.row,m.column)+':'+address(m.row+m.rowCount-1,m.column+m.columnCount-1)+'"/>').join('')+'</mergeCells>':'';
    const geometry=sheet.defaultGeometry,format=geometry?'<sheetFormatPr baseColWidth="8" defaultRowHeight="'+geometry.rowHeight/12700+'"'+(geometry.columnWidth!==undefined?' defaultColWidth="'+geometry.columnWidth/(9525*7)+'"':'')+' customHeight="1"/>':'';
    const graph=createChartGraph(path,sheet.name,sheet.charts??[],chartParts,prefix=>prefix+(++chartIndex)+'.xml');
    const tableGraph=createTableGraph(path,sheet.tables??[],sheet.autoFilter,chartParts,prefix=>prefix+(++tableIndex)+'.xml');
    if(sheet.pivot){
     const cacheId=++pivotCacheIndex,rid='rIdOexPivotCache'+cacheId,pivot=createPivotGraph(document,sheet,path,cacheId,rid,chartParts,prefix=>prefix+(++pivotPartIndex)+'.xml');
     pivotCaches.push(pivot);rels.push('<Relationship Id="'+rid+'" Type="'+REL+'/pivotCacheDefinition" Target="/'+pivot.cachePath+'"/>');
     for(const t of pivot.types)types.push('<Override PartName="/'+t.path+'" ContentType="'+t.type+'"/>');
    }
    for(const t of [...graph.types,...tableGraph.types])types.push('<Override PartName="/'+t.path+'" ContentType="'+t.type+'"/>');
    const filter=sheet.autoFilter&&sheet.autoFilter.tableId===undefined?autoFilterXml(sheet.autoFilter):'';
    const print=printXml(sheet.print);
    put(path,DECL+'<worksheet xmlns="'+NS+'">'+print.properties+view+format+(colXml?'<cols>'+colXml+'</cols>':'')+'<sheetData>'+rowXml+'</sheetData>'+sheetProtectionXml(sheet.protection)+filter+merge+(sheet.conditionalRules??[]).map(r=>ruleXml(r,style.dxfId)).join('')+validationsXml(sheet.dataValidations??[])+print.body+graph.drawing+tableGraph.tableParts+'</worksheet>');
  }
  if(hasDynamicArrays){parts['xl/metadata.xml']=writeDynamicArrayMetadata();rels.push('<Relationship Id="rIdDynamicArrays" Type="'+DYNAMIC_ARRAY_METADATA_REL+'" Target="metadata.xml"/>');types.push('<Override PartName="/xl/metadata.xml" ContentType="'+DYNAMIC_ARRAY_METADATA_TYPE+'"/>');}
  rels.push('<Relationship Id="rIdStyles" Type="'+REL+'/styles" Target="styles.xml"/>');
  put('xl/styles.xml',style.xml());put('xl/workbook.xml',DECL+'<workbook xmlns="'+NS+'" xmlns:r="'+REL+'"><workbookPr date1904="'+Number(document.dateSystem==='1904')+'"/>'+workbookProtectionXml(document.protection)+'<sheets>'+sheets.join('')+'</sheets>'+filterNames(document)+'<calcPr fullCalcOnLoad="1"/>'+pivotCachesXml(pivotCaches)+'</workbook>');
  put('xl/_rels/workbook.xml.rels',DECL+'<Relationships xmlns="'+PKG+'/relationships">'+rels.join('')+'</Relationships>');
  put('_rels/.rels',DECL+'<Relationships xmlns="'+PKG+'/relationships"><Relationship Id="rId1" Type="'+REL+'/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  put('[Content_Types].xml',DECL+'<Types xmlns="'+PKG+'/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="'+CT+'sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="'+CT+'styles+xml"/>'+types.join('')+'</Types>');
  for(const [path,bytes]of chartParts)parts[path]=bytes;
  return writeZip(parts);
}
interface NativeSheet {id:string;path:string;relId:string;numericId:number}
export interface SheetsXlsxSource {document:SheetsDocument;cachedValues:[string,CalculatedValue][];native:{opc:OpcPackage;sheetParts:NativeSheet[];stylesPath?:string;sharedPath?:string;metadataPaths:string[];dynamicMetadataPath?:string;dynamicArrays:Map<string,Map<string,SheetRange>>;themePath?:string;chartGraphs:Map<string,SheetChartGraph>;tableGraphs:Map<string,TableGraph>;pivotGraphs:Map<string,PivotGraph>;conversionBlocked:boolean}}
/** Common Excel extended-properties vectors. Named Ranges is optional
 * derived metadata, never an independent source of name definitions. */
function sheetTitleMetadata(element:Element,names?:readonly string[],book?:WorkbookSnapshot):{count:Element;vector:Element;titles:Element[];named?:{heading:Element;labelPair:Element;countPair:Element;count:Element;titles:Element[]}}|undefined{
 const children=childElements(element),heading=one(children,'HeadingPairs',false),titles=one(children,'TitlesOfParts',false);
 if(!heading&&!titles)return undefined;
 requireProfile(heading&&titles,'Incomplete sheet-title metadata');
 const typed=(e:Element,local:string,allowed:readonly string[]=[])=>{
  requireProfile(e.namespaceURI===VT&&e.localName===local,'Unsupported sheet-title vector type');attrs(e,allowed);return e;
 };
 const single=(e:Element,local:string,allowed:readonly string[]=[])=>{
  const c=childElements(e);requireProfile(c.length===1,'Invalid sheet-title metadata cardinality');return typed(c[0]!,local,allowed);
 };
 attrs(heading,[]);attrs(titles,[]);
 const h=single(heading,'vector',['size','baseType']),v=single(titles,'vector',['size','baseType']);
 requireProfile(['2','4'].includes(get(h,'size')??'')&&get(h,'baseType')==='variant'&&['lpstr','lpwstr'].includes(get(v,'baseType')??''),'Unsupported sheet-title categories');
 const pair=childElements(h);requireProfile(pair.length===Number(get(h,'size')),'Unsupported sheet-title category count');
 const label=single(typed(pair[0]!,'variant'),'lpstr'),count=single(typed(pair[1]!,'variant'),'i4');
 requireProfile(['Worksheets','工作表','Arbeitsblätter','Feuilles de calcul','Hojas de cálculo','ワークシート','워크시트'].includes(leaf(label)),'Unsupported sheet-title category');
 const items=childElements(v).map(e=>typed(e,get(v,'baseType')!));
 const n=integer(leaf(count),1,128);
 const extra=pair.length===4?single(typed(pair[3]!,'variant'),'i4'):undefined;
 const m=extra?integer(leaf(extra),1,256):0;
 if(extra)requireProfile(leaf(single(typed(pair[2]!,'variant'),'lpstr'))==='Named Ranges','Unsupported named-range metadata category');
 requireProfile(n+m===items.length&&integer(get(v,'size'),1,384)===n+m,'Sheet-title count mismatch');
 const values=items.slice(0,n).map(e=>leaf(e));requireProfile(values.every(t=>t.length>0&&t.length<=31),'Invalid sheet-title name');
 if(names)requireProfile(same(values,names),'Sheet-title metadata does not match workbook sheets');
 const labels=items.slice(n).map(e=>leaf(e));
 requireProfile(labels.every(t=>t.length>0&&t.length<=320)&&new Set(labels.map(t=>t.toLowerCase())).size===labels.length,'Invalid named-range title');
 if(book)for(const label of labels){
  const split=label.lastIndexOf('!'),name=split<0?label:label.slice(split+1),scope=split<0?undefined:label.slice(0,split).replace(/^'|'$/g,'').replace(/''/g,"'");
  const printSheet=scope===undefined?undefined:book.sheets.find(sh=>sh.name.toLowerCase()===scope.toLowerCase());
  const builtin=name.replace(/^_xlnm\./i,'').toLowerCase(),printName=builtin==='print_area'?!!printSheet?.print?.area:builtin==='print_titles'?!!(printSheet?.print?.repeatRows||printSheet?.print?.repeatColumns):false;
  requireProfile(printName||(book.definedNames??[]).some(d=>d.name.toLowerCase()===name.toLowerCase()&&(scope===undefined?!d.sheetId:!!d.sheetId&&book.sheets.some(sh=>sh.id===d.sheetId&&sh.name.toLowerCase()===scope.toLowerCase()))),'Named-range title does not match a workbook name');
 }
 return {count,vector:v,titles:items.slice(0,n),...(extra?{named:{heading:h,labelPair:pair[2]!,countPair:pair[3]!,count:extra,titles:items.slice(n)}}:{})};
}
function admitMetadata(opc:OpcPackage,rr:OpcRelationship[],options:ContainerOptions):string[]{
 const seen=new Set<string>(),paths:string[]=[];
 for(const rel of rr){
  if(rel.type===REL+'/officeDocument'){requireProfile(rel.targetPart===opc.mainPart&&!seen.has(rel.type),'Invalid root office document relation');seen.add(rel.type);continue;}
  requireProfile([CORE_REL,EXT_REL].includes(rel.type)&&rel.mode==='Internal'&&rel.targetPart&&!rel.fragment&&!seen.has(rel.type),'Unknown root relationship');
  const path=rel.targetPart;seen.add(rel.type);requireProfile((opc.relationships.get(path)??[]).length===0&&!paths.includes(path),'Unexpected metadata dependencies');
  const element=parseXml(opc.parts.get(path)!,options).documentElement!;
  if(rel.type===CORE_REL)requireProfile(opc.contentTypes.get(path)==='application/vnd.openxmlformats-package.core-properties+xml'&&element.namespaceURI===CP&&element.localName==='coreProperties','Invalid core properties');
  else{
   requireProfile(opc.contentTypes.get(path)==='application/vnd.openxmlformats-officedocument.extended-properties+xml'&&element.namespaceURI===EP&&element.localName==='Properties','Invalid extended properties');
   sheetTitleMetadata(element);
   const keys=new Set<string>();
   for(const child of childElements(element)){const key=child.localName??'';requireProfile(child.namespaceURI===EP&&!keys.has(key)&&(['HeadingPairs','TitlesOfParts'].includes(key)||['Application','AppVersion','Company','Manager','DocSecurity','HyperlinksChanged','LinksUpToDate','ScaleCrop','SharedDoc','Template','TotalTime','PresentationFormat'].includes(key)&&childElements(child).length===0),'Sheet-dependent or unsupported extended property');keys.add(key);if(key==='DocSecurity')requireProfile((child.textContent??'').trim()==='0','Protected workbook metadata');if(key==='SharedDoc')requireProfile(['false','0'].includes((child.textContent??'').trim()),'Shared workbook metadata');}
  }
  paths.push(path);
 }
 requireProfile(seen.has(REL+'/officeDocument'),'Missing workbook relationship');return paths;
}
function verifySelection(e:Element):void{
 plain(e,['pane','activeCell','activeCellId','sqref']);const pane=get(e,'pane');requireProfile(!pane||['topLeft','topRight','bottomLeft','bottomRight'].includes(pane),'Unknown selection pane');
 if(get(e,'activeCell'))coordinate(get(e,'activeCell'));
 if(get(e,'activeCellId')!==undefined)integer(get(e,'activeCellId'),0,10000);
 const sqref=get(e,'sqref');if(sqref){requireProfile(sqref.length<=65536,'Selection range budget');for(const value of sqref.split(/\s+/)){if(value.includes(':'))range(value);else coordinate(value);}}
}
function verifyWorksheetAux(elements:Element[]):Sheet['defaultGeometry']|undefined{
 const dim=one(elements,'dimension',false);if(dim){plain(dim,['ref']);const ref=get(dim,'ref');if(ref?.includes(':'))range(ref);else coordinate(ref);}
 const properties=one(elements,'sheetPr',false);if(properties){attrs(properties,[]);for(const n of nodes(properties,['outlinePr','pageSetUpPr'])){if(n.localName==='outlinePr'){plain(n,['summaryBelow','summaryRight','showOutlineSymbols','applyStyles']);requireProfile(flag(get(n,'summaryBelow'),true)&&flag(get(n,'summaryRight'),true)&&flag(get(n,'showOutlineSymbols'),true)&&!flag(get(n,'applyStyles')),'Nonstandard worksheet outline');}else{plain(n,['autoPageBreaks','fitToPage']);requireProfile(flag(get(n,'autoPageBreaks'),true),'Unsupported page setup mode');}}}
 let geometry:Sheet['defaultGeometry'];
 const format=one(elements,'sheetFormatPr',false);if(format){
  plain(format,['baseColWidth','defaultRowHeight','defaultColWidth','customHeight','zeroHeight','thickTop','thickBottom','outlineLevelRow','outlineLevelCol']);
  requireProfile((get(format,'baseColWidth')??'8')==='8'&&!flag(get(format,'zeroHeight'))&&!flag(get(format,'thickTop'))&&!flag(get(format,'thickBottom'))&&(get(format,'outlineLevelRow')??'0')==='0'&&(get(format,'outlineLevelCol')??'0')==='0','Hidden or nonstandard default geometry/outline outside profile');
  if(get(format,'customHeight')!==undefined)flag(get(format,'customHeight'));
  const height=Math.round(decimal(get(format,'defaultRowHeight')??'15',.0001,409)*12700);
  const width=get(format,'defaultColWidth');
  geometry={rowHeight:height,...(width!==undefined?{columnWidth:Math.round(decimal(width,.0001,255)*9525*7)}:{})};
 }
 const margins=one(elements,'pageMargins',false);if(margins){plain(margins,['left','right','top','bottom','header','footer']);for(const key of ['left','right','top','bottom','header','footer'])decimal(get(margins,key),0,100);}
 return geometry;
}

export function openSheetsXlsx(bytes:Uint8Array,documentId:string,title='Workbook',options:ContainerOptions={}):SheetsXlsxSource{
  const opc=openOpc(bytes,options);requireProfile(opc.kind==='xlsx'&&opc.conformance==='transitional'&&!opc.hasMacros&&!opc.hasSignatures&&!opc.externalRelationships,'Protected or unsupported package');
  const main=opc.mainPart;requireProfile(main,'Missing workbook main part');
  const rr=opc.relationships.get('')??[],metadataPaths=admitMetadata(opc,rr,options);
  const wrels=opc.relationships.get(main)??[];requireProfile(wrels.every(r=>[REL+'/worksheet',REL+'/styles',REL+'/sharedStrings',REL+'/theme',REL+'/pivotCacheDefinition',DYNAMIC_ARRAY_METADATA_REL].includes(r.type)&&r.mode==='Internal'&&r.targetPart&&!r.fragment),'Unknown workbook dependency');
  const targets=wrels.map(r=>r.targetPart!);requireProfile(new Set(targets).size===targets.length,'Aliased workbook dependency');
  for(const rel of wrels){const type=rel.type.slice(REL.length+1),mime=type==='theme'?'application/vnd.openxmlformats-officedocument.theme+xml':CT+type+'+xml';requireProfile(opc.contentTypes.get(rel.targetPart!)===mime,'Unexpected workbook part content type');}
  const expected=new Set(['[Content_Types].xml','_rels/.rels',main,relationFile(main),...metadataPaths,...targets]);
  const chartGraphs=new Map<string,SheetChartGraph>(),tableGraphs=new Map<string,TableGraph>(),dynamicArrays=new Map<string,Map<string,SheetRange>>();
  const dynamicRelations=wrels.filter(r=>r.type===DYNAMIC_ARRAY_METADATA_REL);requireProfile(dynamicRelations.length<=1,'Duplicate dynamic metadata relationship');
  const dynamicMetadataPath=dynamicRelations[0]?.targetPart??undefined,dynamicIndices=dynamicMetadataPath?readDynamicArrayMetadata(opc.parts.get(dynamicMetadataPath)!,options):new Set<number>();
  if(dynamicMetadataPath)requireProfile(!(opc.relationships.get(dynamicMetadataPath)??[]).length,'Unexpected dynamic metadata dependencies');
  const wb=root(opc.parts.get(main)!,'workbook',options);attrs(wb,[]);const children=nodes(wb,['fileVersion','workbookPr','workbookProtection','bookViews','sheets','definedNames','calcPr','pivotCaches']);
  const fileVersion=one(children,'fileVersion',false);if(fileVersion)plain(fileVersion,['appName','lastEdited','lowestEdited','rupBuild']);
  const protection=one(children,'workbookProtection',false),bookProtection=protection?readWorkbookProtection(protection):undefined;
  const defined=one(children,'definedNames',false);if(defined)attrs(defined,[]);
  const bookViews=one(children,'bookViews',false);if(bookViews){attrs(bookViews,[]);const view=one(nodes(bookViews,['workbookView']),'workbookView')!;plain(view,['visibility','minimized','showHorizontalScroll','showVerticalScroll','showSheetTabs','xWindow','yWindow','windowWidth','windowHeight','tabRatio','firstSheet','activeTab','autoFilterDateGrouping']);requireProfile((get(view,'visibility')??'visible')==='visible'&&!flag(get(view,'minimized'))&&flag(get(view,'showHorizontalScroll'),true)&&flag(get(view,'showVerticalScroll'),true)&&flag(get(view,'showSheetTabs'),true),'Hidden/minimized workbook view');for(const key of ['firstSheet','activeTab'])if(get(view,key)!==undefined)integer(get(view,key),0,127);}

  const document=createDocument('sheets',documentId,title);if(bookProtection)document.protection=bookProtection;const pr=one(children,'workbookPr',false);if(pr){plain(pr,['date1904','defaultThemeVersion','filterPrivacy','codeName']);requireProfile(!get(pr,'codeName'),'Macro workbook codeName');document.dateSystem=flag(get(pr,'date1904'))?'1904':'1900';}
  const calc=one(children,'calcPr',false);if(calc){plain(calc,['fullCalcOnLoad','calcId','calcMode','forceFullCalc','calcOnSave','concurrentCalc','concurrentManualCount']);requireProfile((get(calc,'calcMode')??'auto')==='auto','Manual or partial calculation mode');if(get(calc,'fullCalcOnLoad')!==undefined)flag(get(calc,'fullCalcOnLoad'));}
  const styleRel=wrels.filter(r=>r.type===REL+'/styles');requireProfile(styleRel.length<=1,'Duplicate styles relationship');
  const themeRel=wrels.filter(r=>r.type===REL+'/theme');requireProfile(themeRel.length<=1,'Duplicate theme relationship');const theme=themeRel.length?readWorkbookTheme(opc.parts.get(themeRel[0]!.targetPart!)!,options):{};
  const imported=styleRel.length?readStyles(opc.parts.get(styleRel[0].targetPart!)!,options,theme):{font:document.defaultTextStyle,fonts:[document.defaultTextStyle],styles:[{}] as ImportedStyle[],dxfs:[] as ConditionalCellStyle[],named:[] as SheetNamedStyle[],namedIds:new Map<string,number>(),context:theme};
  document.defaultTextStyle=imported.font;if(imported.named.length)document.namedCellStyles=imported.named;
  const sst=wrels.filter(r=>r.type===REL+'/sharedStrings');requireProfile(sst.length<=1,'Duplicate shared strings relationship');let shared:RichString[]=[];
  if(sst.length){const e=root(opc.parts.get(sst[0].targetPart!)!,'sst',options);attrs(e,['count','uniqueCount']);let totalRuns=0;shared=nodes(e,['si']).map(si=>{const value=readRichString(si,imported.context,imported.fonts);totalRuns+=(value.richText?.length??0)+(value.phonetic?.runs.length??0);requireProfile(totalRuns<=200000,'Shared rich run budget');return value;});if(get(e,'uniqueCount')!==undefined)requireProfile(integer(get(e,'uniqueCount'),0,1000000)===shared.length,'Shared string count mismatch');}
  const sheets=one(children,'sheets')!;attrs(sheets,[]);const defs=nodes(sheets,['sheet']);requireProfile(defs.length>=1&&defs.length<=128,'Sheet count outside profile');document.sheets=[];
  if(defined){
   const named:NonNullable<SheetsDocument['definedNames']>=[];
   for(const e of nodes(defined,['definedName'])){
    const name=get(e,'name');requireProfile(name,'Missing defined name');
    if(name==='_xlnm._FilterDatabase'||name==='_xlnm.Print_Area'||name==='_xlnm.Print_Titles')continue;
    const value=leaf(e,['name','localSheetId','hidden','comment']);requireProfile(!flag(get(e,'hidden')),'Hidden name outside profile');
    const scope=get(e,'localSheetId'),comment=get(e,'comment');
    named.push({name,source:formulaFromXlsx('='+value),...(scope===undefined?{}:{sheetId:'sheet-'+(integer(scope,0,defs.length-1)+1)}),...(comment===undefined?{}:{comment})});
   }
   if(named.length)document.definedNames=named;
  }
  const used=new Set<string>(),ids=new Set<number>(),cachedValues:[string,CalculatedValue][]=[],sheetParts:NativeSheet[]=[];
  let cellCount=0,worksheetAuxiliary=false;
  const scalar=(type:string|undefined,content:string|undefined):CalculatedValue=>{
    if(type==='str')return {kind:'string',value:decodeText(content??'')};
    if(content===undefined){requireProfile(!type||type==='n','Missing typed cell value');return {kind:'blank'};}
    if(!type||type==='n')return {kind:'number',value:decimal(content)};
    if(type==='b'){requireProfile(content==='0'||content==='1','Invalid boolean cell');return {kind:'boolean',value:content==='1'};}
    if(type==='e'){requireProfile(ERROR.has(content),'Unsupported error value');return {kind:'error',value:content as Extract<CalculatedValue,{kind:'error'}>['value']};}
    if(type==='s'){const entry=shared[integer(content,0,shared.length-1)]!;return {kind:'string',value:entry.text,...(entry.phonetic?{phonetic:entry.phonetic}:{})};}
    throw new OfficeError('unsupported','Unsupported XLSX cell type');
  };
  for(const [i,def] of defs.entries()){
    plain(def,['name','sheetId','r:id','state']);requireProfile((get(def,'state')??'visible')==='visible','Hidden worksheet outside profile');const name=get(def,'name');requireProfile(name,'Missing sheet name');
    const sheetNo=integer(get(def,'sheetId'),1,2147483647);requireProfile(!ids.has(sheetNo),'Duplicate sheet ID');ids.add(sheetNo);
    const id=def.getAttributeNS(REL,'id'),rel=wrels.find(r=>r.id===id&&r.type===REL+'/worksheet');requireProfile(rel?.targetPart&&!used.has(rel.targetPart),'Missing or duplicate sheet relationship');used.add(rel.targetPart);
    const sheet:Sheet={id:'sheet-'+(i+1),name,cells:{},rows:{},columns:{},merges:[]};const arrayRanges=new Map<string,SheetRange>();
    sheetParts.push({id:sheet.id,path:rel.targetPart,relId:rel.id,numericId:sheetNo});
    const inspected=takeInspectedWorksheet(opc,rel.targetPart,options);
    const top=inspected?inspected.documentElement:root(opc.parts.get(rel.targetPart)!,'worksheet',options);
    requireProfile(top?.namespaceURI===NS&&top.localName==='worksheet','Unexpected XML root');attrs(top,[]);const elements=nodes(top,['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetProtection','protectedRanges','autoFilter','mergeCells','conditionalFormatting','dataValidations','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','drawing','tableParts']);const drawing=one(elements,'drawing',false),tables=one(elements,'tableParts',false),filter=one(elements,'autoFilter',false);
    requireProfile(!(drawing&&tables),'Combined drawing/table dependency graph outside profile');
    const sheetProtection=readSheetProtection(elements);if(sheetProtection)sheet.protection=sheetProtection;
    if(drawing){const graph=readChartGraph(opc,rel.targetPart,drawing,name,options,expected);sheet.charts=graph.charts;chartGraphs.set(sheet.id,graph);}
    else if(tables){const graph=readTableGraph(opc,rel.targetPart,tables,options,expected);sheet.tables=graph.tables;if(graph.filter)sheet.autoFilter=graph.filter;tableGraphs.set(sheet.id,graph);}
    else requireProfile((opc.relationships.get(rel.targetPart)??[]).every(r=>r.type===REL+'/pivotTable'&&r.mode==='Internal'&&r.targetPart&&!r.fragment),'Unexpected worksheet relationship');
    if(filter){requireProfile(!sheet.autoFilter,'Multiple active filters outside profile');sheet.autoFilter=readAutoFilter(filter);}const rules=readConditionalRules(elements,imported.dxfs,imported.context);if(rules.length)sheet.conditionalRules=rules;const validations=readValidations(elements);if(validations.length)sheet.dataValidations=validations;const defaultGeometry=verifyWorksheetAux(elements);if(defaultGeometry)sheet.defaultGeometry=defaultGeometry;const print=readPrintSettings(elements);if(print)sheet.print=print;worksheetAuxiliary||=elements.some(e=>['sheetPr','sheetFormatPr','pageMargins'].includes(e.localName??''));
    const views=one(elements,'sheetViews',false);if(views){attrs(views,[]);const view=one(nodes(views,['sheetView']),'sheetView')!;attrs(view,['workbookViewId','rightToLeft','showGridLines','tabSelected','zoomScale','zoomScaleNormal','zoomScaleSheetLayoutView','zoomScalePageLayoutView','topLeftCell','showZeros','showOutlineSymbols','showRowColHeaders','view']);requireProfile((get(view,'view')??'normal')==='normal'&&flag(get(view,'showZeros'),true)&&flag(get(view,'showOutlineSymbols'),true)&&flag(get(view,'showRowColHeaders'),true),'Unsupported worksheet view mode');if(get(view,'topLeftCell'))coordinate(get(view,'topLeftCell'));requireProfile(get(view,'workbookViewId')==='0','Unsupported workbook view');sheet.view={};if(get(view,'rightToLeft')!==undefined)sheet.view.rightToLeft=flag(get(view,'rightToLeft'));if(get(view,'showGridLines')!==undefined)sheet.view.showGridLines=flag(get(view,'showGridLines'));const viewNodes=nodes(view,['pane','selection']);for(const sel of viewNodes.filter(x=>x.localName==='selection'))verifySelection(sel);const pane=one(viewNodes,'pane',false);if(pane){plain(pane,['xSplit','ySplit','topLeftCell','activePane','state']);requireProfile(get(pane,'state')==='frozen','Unsupported split pane');const fc=integer(get(pane,'xSplit')??'0',0,16383),fr=integer(get(pane,'ySplit')??'0',0,1048575);requireProfile(fr||fc,'Empty frozen pane');requireProfile(get(pane,'topLeftCell')===address(fr+1,fc+1),'Noncanonical frozen pane origin');requireProfile(get(pane,'activePane')===(fr&&fc?'bottomRight':fr?'bottomLeft':'topRight'),'Unexpected active pane');sheet.view.frozenRows=fr;sheet.view.frozenColumns=fc;}if(!Object.keys(sheet.view).length)delete sheet.view;}
    const cols=one(elements,'cols',false);if(cols){attrs(cols,[]);for(const e of nodes(cols,['col'])){plain(e,['min','max','width','customWidth','hidden']);const start=integer(get(e,'min'),1,16384),end=integer(get(e,'max'),start,16384);const width=get(e,'width'),hidden=get(e,'hidden'),numericWidth=width===undefined?undefined:decimal(width,0,255);requireProfile(numericWidth!==0||flag(hidden),'Zero-width visible column outside profile');for(let col=start;col<=end;col++){requireProfile(!sheet.columns[col],'Overlapping column metadata');sheet.columns[col]={...(numericWidth!==undefined&&numericWidth>0?{width:Math.round(numericWidth*9525*7)}:{}),...(hidden!==undefined?{hidden:flag(hidden)}:{})};}}}
    const data=one(elements,'sheetData')!;attrs(data,[]);const rowSeen=new Set<number>();for(const row of nodes(data,['row'])){attrs(row,['r','ht','customHeight','hidden','spans']);if(get(row,'spans'))requireProfile(/^\d+:\d+$/.test(get(row,'spans')!),'Invalid row spans');const r=integer(get(row,'r'),1,1048576);requireProfile(!rowSeen.has(r),'Duplicate row');rowSeen.add(r);const ht=get(row,'ht'),hidden=get(row,'hidden');if(ht!==undefined||hidden!==undefined)sheet.rows[r]={...(ht!==undefined?{height:Math.round(decimal(ht,.00001,409)*12700)}:{}),...(hidden!==undefined?{hidden:flag(hidden)}:{})};
      for(const el of nodes(row,['c'])){requireProfile(++cellCount<=100000,'Cell budget exceeded');attrs(el,['r','s','t','cm','ph']);requireProfile(!flag(get(el,'ph')),'Visible phonetic annotation outside profile');const [rr,c]=coordinate(get(el,'r'));requireProfile(rr===r,'Cell row mismatch');const key=r+':'+c;requireProfile(!sheet.cells[key],'Duplicate cell');const st=imported.styles[integer(get(el,'s')??'0',0,imported.styles.length-1)];const type=get(el,'t'),ch=nodes(el,['f','v','is']),f=one(ch,'f',false),v=one(ch,'v',false),is=one(ch,'is',false);let value:Cell['value'];let richText:SheetRichRun[]|undefined;
        if(f){requireProfile(!is&&type!=='s'&&type!=='inlineStr','Invalid formula cell');const cm=get(el,'cm'),isArray=get(f,'t')==='array';
          if(isArray){requireProfile(cm!==undefined&&dynamicIndices.has(integer(cm,1,10000)),'Legacy or unknown array formula metadata');const bounds=arrayRange(get(f,'ref'));requireProfile(bounds.row===r&&bounds.column===c&&bounds.rowCount*bounds.columnCount<=100000,'Invalid dynamic array bounds');arrayRanges.set(key,bounds);for(const flagName of ['aca','ca'])if(get(f,flagName)!==undefined)flag(get(f,flagName));}
          else requireProfile(cm===undefined,'Metadata on a non-array formula');
          const source=formulaFromXlsx('='+leaf(f,isArray?['t','ref','aca','ca']:[]));requireProfile(formulaIsSupported(parseFormula(source),visibleDefinedNames(document,sheet.id)),'Unknown formula outside editable profile');value={kind:'formula',source};if(v){const content=leaf(v);if(content!==''||type==='str')cachedValues.push([calculationKey(sheet.id,r,c),scalar(type,content)]);}}
        else if(type==='inlineStr'){requireProfile(get(el,'cm')===undefined,'Metadata without an array formula');requireProfile(is&&!v,'Invalid inline string');const rich=readRichString(is,imported.context,imported.fonts);value={kind:'string',value:rich.text,...(rich.phonetic?{phonetic:rich.phonetic}:{})};richText=rich.richText;}
        else{requireProfile(get(el,'cm')===undefined,'Metadata without an array formula');requireProfile(!is,'Unexpected inline string');const content=v?leaf(v):undefined;value=scalar(type,content);if(type==='s')richText=shared[integer(content,0,shared.length-1)].richText;}
        sheet.cells[key]={value,...st,...(richText?{richText}:{})};
      }}
    if(arrayRanges.size){
      const owners=new Set<string>();let area=0;
      for(const [anchor,bounds]of arrayRanges){requireProfile((area+=bounds.rowCount*bounds.columnCount)<=100000,'Dynamic array cache budget exceeded');for(let r=bounds.row;r<bounds.row+bounds.rowCount;r++)for(let c=bounds.column;c<bounds.column+bounds.columnCount;c++){const key=r+':'+c;requireProfile(!owners.has(key),'Overlapping dynamic arrays');owners.add(key);if(key===anchor)continue;const cell=sheet.cells[key];if(!cell)continue;requireProfile(cell.value.kind!=='formula'&&!cell.richText&&!(cell.value.kind==='string'&&cell.value.phonetic),'Dynamic array overlaps independent source content');cachedValues.push([calculationKey(sheet.id,r,c),cell.value]);const preserved={...cell,value:{kind:'blank' as const}};if(Object.keys(preserved).length>1)sheet.cells[key]=preserved;else delete sheet.cells[key];}}
      dynamicArrays.set(sheet.id,arrayRanges);
    }
    const merges=one(elements,'mergeCells',false);if(merges){attrs(merges,['count']);sheet.merges=nodes(merges,['mergeCell']).map(e=>{plain(e,['ref']);return range(get(e,'ref'));});if(get(merges,'count')!==undefined)requireProfile(integer(get(merges,'count'),0,10000)===sheet.merges.length,'Merge count mismatch');}
    const overlaps=(a:SheetRange,b:SheetRange)=>a.row<b.row+b.rowCount&&b.row<a.row+a.rowCount&&a.column<b.column+b.columnCount&&b.column<a.column+a.columnCount;
    for(const bounds of arrayRanges.values())if(bounds.rowCount*bounds.columnCount>1)requireProfile(!sheet.merges.some(m=>overlaps(bounds,m))&&!sheet.tables?.some(t=>overlaps(bounds,t.range)),'Dynamic array cache overlaps merge or table source');
    // Covered non-anchor values may not be discarded in a semantic editor.
    for(const [key,cell] of Object.entries(sheet.cells)){if(cell.value.kind==='blank')continue;const [r,c]=key.split(':').map(Number);requireProfile(!sheet.merges.some(m=>r>=m.row&&r<m.row+m.rowCount&&c>=m.column&&c<m.column+m.columnCount&&(r!==m.row||c!==m.column)),'Merged cell hides source content');}
    document.sheets.push(sheet);
    // The hidden flag in SpreadsheetML is also the filter's materialized
    // visibility. Separate the computed exclusion from manual dimensions.
    if(sheet.autoFilter){
     for(const row of filterHidden(document,sheet)){
      const dim=sheet.rows[row];if(dim?.hidden){delete dim.hidden;if(!Object.keys(dim).length)delete sheet.rows[row];}
     }
    }
  }
  if(defined){
   const seen=new Set<number>();
   for(const e of nodes(defined,['definedName'])){
    if(get(e,'name')==='_xlnm.Print_Area'||get(e,'name')==='_xlnm.Print_Titles'){const index=integer(get(e,'localSheetId'),0,document.sheets.length-1);readPrintName(e,document.sheets[index]!);continue;}
    if(get(e,'name')!=='_xlnm._FilterDatabase')continue;
    const value=leaf(e,['name','localSheetId','hidden']),index=integer(get(e,'localSheetId'),0,document.sheets.length-1),sheet=document.sheets[index]!;
    requireProfile(get(e,'name')==='_xlnm._FilterDatabase'&&flag(get(e,'hidden'))&&!seen.has(index)&&sheet.autoFilter&&sheet.autoFilter.tableId===undefined,'Named formula or unsupported defined name');
    const canonical=filterDbRef(sheet.name,sheet.autoFilter.range),unquoted=/^[A-Za-z0-9_.]+$/.test(sheet.name)?canonical.replace("'"+sheet.name+"'!",sheet.name+'!'):canonical;
    requireProfile(value===canonical||value===unquoted,'Filter database reference mismatch');seen.add(index);
   }
  }
  validateDefinedNameProfile(document);validateDataValidationProfile(document);validateConditionalProfile(document);
  requireProfile(used.size===wrels.filter(r=>r.type===REL+'/worksheet').length,'Unreferenced worksheet dependency');
  const pivotGraphs=readPivotGraphs(opc,main,one(children,'pivotCaches',false),document,sheetParts,expected,options);
  const chartOwners=new Set([...chartGraphs.values(),...tableGraphs.values()].flatMap(g=>g.parts.filter(p=>p.endsWith('.rels')).map(p=>{const i=p.lastIndexOf('/_rels/');return p.slice(0,i+1)+p.slice(i+7,-5);})));
  requireProfile(opc.parts.size===expected.size&&[...opc.parts.keys()].every(p=>expected.has(p))&&[...opc.relationships.keys()].every(p=>p===''||p===main||chartOwners.has(p)||[...pivotGraphs.values()].some(g=>g.owners.includes(p))),'Unknown package parts/dependencies');
  for(const path of metadataPaths)if(opc.contentTypes.get(path)==='application/vnd.openxmlformats-officedocument.extended-properties+xml')sheetTitleMetadata(parseXml(opc.parts.get(path)!,options).documentElement!,document.sheets.map(s=>s.name),document);
  return {document:validateDocument(document) as SheetsDocument,cachedValues,native:{opc,sheetParts,stylesPath:styleRel[0]?.targetPart??undefined,sharedPath:sst[0]?.targetPart??undefined,metadataPaths,dynamicMetadataPath,dynamicArrays,themePath:themeRel[0]?.targetPart??undefined,chartGraphs,tableGraphs,pivotGraphs,conversionBlocked:!!(document.protection||document.sheets.some(s=>s.protection||Object.values(s.cells).some(c=>c.protection||c.value.kind==='string'&&c.value.phonetic))||pivotGraphs.size||document.definedNames?.length||dynamicArrays.size||chartGraphs.size||tableGraphs.size||document.sheets.some(s=>s.autoFilter||s.dataValidations?.length||s.print)||metadataPaths.length||themeRel.length||worksheetAuxiliary||one(children,'bookViews',false)||one(children,'fileVersion',false))}};
}
/** Append only newly required styles; original style ids never move. */
function mergeSourceStyles(source:SheetsXlsxSource,generated:SheetsXlsxSource):{mapping:number[];dxfMapping:number[];fontMapping:number[];bytes?:Uint8Array}{
 const native=source.native,canonical=generated.native,generatedPath=canonical.stylesPath!;
 const fresh=canonical.opc.parts.get(generatedPath)!;
 const generatedStyles=readStyles(fresh,{});
 if(!native.stylesPath)return {mapping:generatedStyles.styles.map((_,i)=>i),dxfMapping:generatedStyles.dxfs.map((_,i)=>i),fontMapping:generatedStyles.fonts.map((_,i)=>i),bytes:fresh};
 const before=native.opc.parts.get(native.stylesPath)!;
 const theme=native.themePath?readWorkbookTheme(native.opc.parts.get(native.themePath)!,{}):{};
 const oldStyles=readStyles(before,{},theme);
 requireProfile(same(oldStyles.font,generatedStyles.font),'Changing the source workbook default font is outside this profile');
 requireProfile(same(oldStyles.named,generatedStyles.named),'Changing source named cell style definitions is outside this profile');
 const mapping=generatedStyles.styles.map(style=>oldStyles.styles.findIndex(old=>same(old,style)));
 const dxfMapping=generatedStyles.dxfs.map(style=>oldStyles.dxfs.findIndex(old=>same(old,style)));
 const fontMapping=generatedStyles.fonts.map(font=>oldStyles.fonts.findIndex(old=>same(old,font)));
 if(mapping.every(i=>i>=0)&&dxfMapping.every(i=>i>=0)&&fontMapping.every(i=>i>=0))return {mapping,dxfMapping,fontMapping};
 const oldDoc=parseXml(before),newDoc=parseXml(fresh),old=oldDoc.documentElement!,next=newDoc.documentElement!;
 const element=(parent:Element,name:string)=>childElements(parent).find(e=>e.namespaceURI===NS&&e.localName===name);
 const oldXfs=element(old,'cellXfs')!,newXfs=childElements(element(next,'cellXfs')!);
 const oldNum=element(old,'numFmts');let numFmts=oldNum;
 const newNum=element(next,'numFmts'),numMap=new Map<number,number>(),existingNumbers=new Map<string,number>(),usedNumbers=new Set<number>();
 if(oldNum)for(const item of childElements(oldNum)){const id=integer(get(item,'numFmtId'),164,65535);existingNumbers.set(get(item,'formatCode')!,id);usedNumbers.add(id);}
 const formatId=(id:number):number=>{
  if(id<164)return id;
  if(numMap.has(id))return numMap.get(id)!;
  const freshFmt=childElements(newNum!).find(item=>Number(get(item,'numFmtId'))===id);requireProfile(freshFmt,'Missing generated custom format');
  const code=get(freshFmt,'formatCode')!;let target=existingNumbers.get(code);
  if(target===undefined){
   target=164;while(usedNumbers.has(target))target++;requireProfile(target<=65535,'Custom number format ids exhausted');
   usedNumbers.add(target);existingNumbers.set(code,target);
   if(!numFmts){numFmts=oldDoc.createElementNS(NS,'numFmts');old.insertBefore(numFmts,element(old,'fonts')!);}
   const node=oldDoc.importNode(freshFmt,true) as Element;node.setAttribute('numFmtId',String(target));numFmts.appendChild(node);numFmts.setAttribute('count',String(childElements(numFmts).length));
  }
  numMap.set(id,target);return target;
 };
 const components=new Map<string,Map<number,number>>([['fonts',new Map(fontMapping.map((id,i)=>[i,id] as const).filter(([,id])=>id>=0))]]);
 const component=(name:string,id:number):number=>{
  let cache=components.get(name);if(!cache){cache=new Map([[0,0]]);if(name==='fills')cache.set(1,1);components.set(name,cache);}
  if(cache.has(id))return cache.get(id)!;
  const original=element(old,name)!,node=childElements(element(next,name)!)[id];requireProfile(node,'Missing generated style component');
  const target=childElements(original).length;requireProfile(target<64000,'Style component budget exceeded');
  original.appendChild(oldDoc.importNode(node,true));original.setAttribute('count',String(target+1));cache.set(id,target);return target;
 };
 for(const [index,id]of mapping.entries()){
  if(id>=0)continue;
  const xf=oldDoc.importNode(newXfs[index]!,true) as Element;
  for(const [attribute,table]of [['fontId','fonts'],['fillId','fills'],['borderId','borders']] as const)xf.setAttribute(attribute,String(component(table,Number(get(xf,attribute)))));
  xf.setAttribute('numFmtId',String(formatId(Number(get(xf,'numFmtId')))));
  const name=generatedStyles.styles[index]!.namedStyle;if(name)xf.setAttribute('xfId',String(oldStyles.namedIds.get(name)!));
  const target=childElements(oldXfs).length;requireProfile(target<64000,'Cell style budget exceeded');
  oldXfs.appendChild(xf);oldXfs.setAttribute('count',String(target+1));mapping[index]=target;
 }
 let oldDxfs=element(old,'dxfs');const newDxfs=element(next,'dxfs');
 for(const [i,id]of dxfMapping.entries())if(id<0){
  if(!oldDxfs){oldDxfs=oldDoc.createElementNS(NS,'dxfs');old.insertBefore(oldDxfs,element(old,'tableStyles')??element(old,'colors')??null);}
  const target=childElements(oldDxfs).length;requireProfile(target<64000,'Differential style budget');
  oldDxfs.appendChild(oldDoc.importNode(childElements(newDxfs!)[i]!,true));oldDxfs.setAttribute('count',String(target+1));dxfMapping[i]=target;
 }
 for(const [i,id] of fontMapping.entries())if(id<0)fontMapping[i]=component('fonts',i);
 return {mapping,dxfMapping,fontMapping,bytes:xmlBytes(oldDoc)};
}
function worksheetCells(top:Element):Map<string,Element>{
 const data=one(childElements(top),'sheetData')!,out=new Map<string,Element>();
 for(const row of childElements(data))for(const cell of childElements(row)){const [r,c]=coordinate(get(cell,'r'));out.set(r+':'+c,cell);}
 return out;
}
function effectiveCellStyle(cell:Cell|undefined):unknown{return {style:cell?.style??{},numberFormat:cell?.numberFormat??'General',namedStyle:cell?.namedStyle,protection:cell?.protection};}
function dimensionRef(sheet:Sheet,derivedKeys:Iterable<string>=[]):string{
 let r1=1048576,c1=16384,r2=1,c2=1,any=false;
 const take=(r:number,c:number)=>{any=true;r1=Math.min(r1,r);c1=Math.min(c1,c);r2=Math.max(r2,r);c2=Math.max(c2,c);};
 for(const key of Object.keys(sheet.cells)){const [r,c]=key.split(':').map(Number);take(r!,c!);}
 for(const key of derivedKeys){const [r,c]=key.split(':').map(Number);take(r!,c!);}
 for(const m of sheet.merges){take(m.row,m.column);take(m.row+m.rowCount-1,m.column+m.columnCount-1);}
 if(!any)return 'A1';
 const a=address(r1,c1),b=address(r2,c2);return a===b?a:a+':'+b;
}
function sheetOutput(source:SheetsXlsxSource,prior:NativeSheet|undefined,generated:SheetsXlsxSource,index:number,styles:number[],dxfs:number[],fonts:number[]):Uint8Array{
 const fresh=generated.document.sheets[index]!,freshPath=generated.native.sheetParts[index]!.path;
 const nextDoc=parseXml(generated.native.opc.parts.get(freshPath)!),next=nextDoc.documentElement!;
 const old=prior?source.document.sheets.find(s=>s.id===prior.id):undefined;
 const oldDoc=prior?parseXml(source.native.opc.parts.get(prior.path)!):undefined,top=oldDoc?.documentElement??next;
 const doc=oldDoc??nextDoc,oldCells=oldDoc?worksheetCells(top):new Map<string,Element>();
 const sourceCache=new Map(source.cachedValues),freshCache=new Map(generated.cachedValues);
 const oldId=old?.id??'',freshId=fresh.id;
 const unchangedFormula=(key:string)=>same(sourceCache.get(oldId+'!'+key),freshCache.get(freshId+'!'+key));
 const equalSheet=old&&same({...old,id:fresh.id},fresh);
 const cacheKeys=(map:Map<string,CalculatedValue>,id:string)=>[...map.keys()].filter(k=>k.startsWith(id+'!')).map(k=>k.slice(id.length+1)).sort();
 const oldCacheKeys=cacheKeys(sourceCache,oldId),newCacheKeys=cacheKeys(freshCache,freshId);
 const equalCaches=equalSheet&&same(oldCacheKeys,newCacheKeys)&&newCacheKeys.every(unchangedFormula);
 const metadataSignature=(cell:Element)=>{const f=one(childElements(cell),'f',false);return [get(cell,'cm'),f&&get(f,'t'),f&&get(f,'ref')];};
 const equalArrays=same(Object.fromEntries(source.native.dynamicArrays.get(oldId)??[]),Object.fromEntries(generated.native.dynamicArrays.get(freshId)??[]));
 if(prior&&equalSheet&&equalCaches&&equalArrays)return source.native.opc.parts.get(prior.path)!;
 const nextCells=worksheetCells(next),nextData=one(childElements(next),'sheetData')!;
 for(const [key,cell]of nextCells){
  const current=fresh.cells[key]!,previous=old?.cells[key],sourceCell=oldCells.get(key);
  // Retain unchanged cell XML including source shared-string index and theme
  // style id. Formula caches are updated whenever derived values differ.
  if(oldDoc&&sourceCell&&same(previous,current)&&(!sourceCache.has(oldId+'!'+key)&&!freshCache.has(freshId+'!'+key)||unchangedFormula(key))&&same(metadataSignature(sourceCell),metadataSignature(cell))){
   cell.parentNode!.replaceChild(nextDoc.importNode(sourceCell,true),cell);continue;
  }
  let mapped=styles[integer(get(cell,'s')??'0',0,styles.length-1)]!;
  if(sourceCell&&same(effectiveCellStyle(previous),effectiveCellStyle(current)))mapped=Number(get(sourceCell,'s')??'0');
  if(mapped)cell.setAttribute('s',String(mapped));else cell.removeAttribute('s');
  const inline=one(childElements(cell),'is',false),phonetic=inline?one(childElements(inline),'phoneticPr',false):undefined;
  if(phonetic)phonetic.setAttribute('fontId',String(fonts[integer(get(phonetic,'fontId'),0,fonts.length-1)]!));
 }
 const mapRules=(root:Element)=>{for(const group of childElements(root).filter(e=>e.localName==='conditionalFormatting'))for(const rule of childElements(group))if(get(rule,'dxfId')!==undefined)rule.setAttribute('dxfId',String(dxfs[integer(get(rule,'dxfId'),0,dxfs.length-1)]!));};
 if(!oldDoc){mapRules(next);return xmlBytes(nextDoc);}
 const order=['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetProtection','protectedRanges','autoFilter','mergeCells','conditionalFormatting','dataValidations','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','drawing','tableParts'];
 const replace=(name:string,value:Element|undefined)=>{
  const existing=one(childElements(top),name,false);
  if(!value){if(existing)top.removeChild(existing);return;}
  const copy=doc.importNode(value,true);
  if(existing)top.replaceChild(copy,existing);
  else{const later=childElements(top).find(e=>order.indexOf(e.localName!)>order.indexOf(name));top.insertBefore(copy,later??null);}
 };
 // Row metadata is entirely represented by the model except the source
 // optimization hint spans, which is intentionally regenerated/omitted.
 replace('sheetData',nextData);
 if(!same(old?.protection,fresh.protection)){replace('sheetProtection',one(childElements(next),'sheetProtection',false));replace('protectedRanges',one(childElements(next),'protectedRanges',false));}
 if(!same(old?.autoFilter,fresh.autoFilter))replace('autoFilter',one(childElements(next),'autoFilter',false));
 if(!same(old?.defaultGeometry,fresh.defaultGeometry))replace('sheetFormatPr',one(childElements(next),'sheetFormatPr',false));
 if(!same(old?.columns,fresh.columns))replace('cols',one(childElements(next),'cols',false));
 if(!same(old?.merges,fresh.merges))replace('mergeCells',one(childElements(next),'mergeCells',false));
 if(!same(old?.conditionalRules,fresh.conditionalRules)){
  for(const group of childElements(top).filter(e=>e.localName==='conditionalFormatting'))top.removeChild(group);
  mapRules(next);const later=childElements(top).find(e=>['dataValidations','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','drawing','tableParts'].includes(e.localName??''));
  for(const group of childElements(next).filter(e=>e.localName==='conditionalFormatting'))top.insertBefore(doc.importNode(group,true),later??null);
 }
 if(!same(old?.dataValidations,fresh.dataValidations))replace('dataValidations',one(childElements(next),'dataValidations',false));
 if(!same(old?.print,fresh.print)){
  for(const name of ['printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks'])replace(name,one(childElements(next),name,false));
  const priorPr=one(childElements(top),'sheetPr',false),freshPr=one(childElements(next),'sheetPr',false);
  const priorSetup=priorPr?one(childElements(priorPr),'pageSetUpPr',false):undefined,newSetup=freshPr?one(childElements(freshPr),'pageSetUpPr',false):undefined;
  if(priorPr){if(priorSetup)priorPr.removeChild(priorSetup);if(newSetup)priorPr.appendChild(doc.importNode(newSetup,true));if(!childElements(priorPr).length)priorPr.parentNode!.removeChild(priorPr);}
  else if(freshPr)replace('sheetPr',freshPr);
 }

 if(!same(old?.view,fresh.view)){
  const view=one(childElements(top),'sheetViews',false),newView=one(childElements(next),'sheetViews',false);
  if(view&&newView){
   const previous=one(childElements(view),'sheetView')!,replacement=one(childElements(newView),'sheetView')!;
   for(const key of ['zoomScale','zoomScaleNormal','zoomScaleSheetLayoutView','zoomScalePageLayoutView','showZeros','showOutlineSymbols','showRowColHeaders','view','tabSelected'])if(previous.hasAttribute(key))replacement.setAttribute(key,previous.getAttribute(key)!);
  }
  replace('sheetViews',newView);
 }
 const dimension=one(childElements(top),'dimension',false);if(dimension)dimension.setAttribute('ref',dimensionRef(fresh,nextCells.keys()));
 return xmlBytes(doc);
}
/** Preserve original native workbook graph, inactive metadata and all
 * source-owned styles. New cells/styles/sheets are mapped to the original
 * identifiers; only dependencies whose model data changed are regenerated. */
export function saveSheetsXlsx(bytes:Uint8Array,input:WorkbookSnapshot):Uint8Array{
 const model=validateDocument(input);requireProfile(model.kind==='sheets','Expected workbook');
 const original=openSheetsXlsx(bytes,model.documentId,model.title),native=original.native,opc=native.opc;
 if(same(original.document,model))return bytes.slice();
 const retainedArrayAnchors=new Set<string>();
 for(const sheet of model.sheets){
  const previous=original.document.sheets.find(s=>s.id===sheet.id);
  for(const key of native.dynamicArrays.get(sheet.id)?.keys()??[]){
   const value=sheet.cells[key]?.value,oldValue=previous?.cells[key]?.value;
   if(value?.kind==='formula'&&oldValue?.kind==='formula'&&value.source===oldValue.source){
    const [row,column]=key.split(':').map(Number);retainedArrayAnchors.add(calculationKey(sheet.id,row!,column!));
   }
  }
 }
 const generated=openSheetsXlsx(writeSheetsXlsx(model,retainedArrayAnchors),model.documentId,model.title),stylePlan=mergeSourceStyles(original,generated);
 const parts=new Map(opc.parts),main=opc.mainPart!,mainDoc=parseXml(parts.get(main)!),top=mainDoc.documentElement!;
 const sheetList=one(childElements(top),'sheets')!,oldDefinitions=childElements(sheetList),byId=new Map(native.sheetParts.map((p,i)=>[p.id,{...p,element:oldDefinitions[i]!}]));
 const oldRels=opc.relationships.get(main)??[],relDoc=parseXml(parts.get(relationFile(main))!),relTop=relDoc.documentElement!;
 const usedRelIds=new Set(oldRels.map(r=>r.id)),usedSheetIds=new Set(native.sheetParts.map(s=>s.numericId)),usedPaths=new Set([...parts.keys()].map(x=>x.toLowerCase()));
 const allocate=(base:string,set:Set<string>)=>{let index=1,value=base+index;while(set.has(value))value=base+(++index);set.add(value);return value;};
 const nextPath=(prefix:string,suffix:string)=>{let i=1,p=prefix+i+suffix;while(usedPaths.has(p.toLowerCase()))p=prefix+(++i)+suffix;usedPaths.add(p.toLowerCase());return p;};
 const typesDoc=parseXml(parts.get('[Content_Types].xml')!),types=typesDoc.documentElement!;
 const typeNode=(path:string)=>childElements(types).find(e=>e.localName==='Override'&&get(e,'PartName')?.toLowerCase()===('/'+path).toLowerCase());
 const addType=(path:string,contentType:string)=>{const e=typesDoc.createElementNS(PKG+'/content-types','Override');e.setAttribute('PartName','/'+path);e.setAttribute('ContentType',contentType);types.appendChild(e);};
 const removeType=(path:string)=>{const node=typeNode(path);if(node)types.removeChild(node);};
 const addRel=(id:string,type:string,path:string)=>{const e=relDoc.createElementNS(PKG+'/relationships','Relationship');e.setAttribute('Id',id);e.setAttribute('Type',REL+'/'+type);e.setAttribute('Target','/'+path);relTop.appendChild(e);};
 let graphChanged=false,typesChanged=false,mainChanged=false;
 const pivotsChanged=!same(pivotSignature(original.document),pivotSignature(model));
 if(pivotsChanged){
  for(const g of native.pivotGraphs.values()){
   for(const path of g.parts)parts.delete(path);
   for(const path of g.typedParts)removeType(path);
   const rel=childElements(relTop).find(e=>get(e,'Id')===g.cacheRelId);if(rel)relTop.removeChild(rel);
  }
  const old=one(childElements(top),'pivotCaches',false);if(old)top.removeChild(old);
  graphChanged=typesChanged=mainChanged=true;
 }

 if(generated.native.dynamicMetadataPath&&!native.dynamicMetadataPath){const path=nextPath('xl/office-ex-dynamic-metadata-','.xml');parts.set(path,writeDynamicArrayMetadata());addRel(allocate('rIdOexDynamicArrays',usedRelIds),'sheetMetadata',path);addType(path,DYNAMIC_ARRAY_METADATA_TYPE);graphChanged=typesChanged=true;}
 const currentIds=new Set(model.sheets.map(s=>s.id));
 for(const prior of native.sheetParts)if(!currentIds.has(prior.id)){
  parts.delete(prior.path);removeType(prior.path);
  const graph=native.chartGraphs.get(prior.id)??native.tableGraphs.get(prior.id);if(graph){for(const p of graph.parts)parts.delete(p);for(const p of graph.typedParts)removeType(p);}
  const rel=childElements(relTop).find(e=>get(e,'Id')===prior.relId)!;relTop.removeChild(rel);graphChanged=typesChanged=mainChanged=true;
 }
 const newPaths:string[]=[],newDefs:Element[]=[];
 for(const [i,sheet]of model.sheets.entries()){
  const prior=byId.get(sheet.id);let path:string,def:Element;
  if(prior){
   path=prior.path;def=prior.element;
   if(get(def,'name')!==sheet.name){def.setAttribute('name',sheet.name);mainChanged=true;}
  }else{
   path=nextPath('xl/worksheets/office-ex-sheet-','.xml');
   const relId=allocate('rIdOexSheet',usedRelIds);let numericId=1;while(usedSheetIds.has(numericId))numericId++;usedSheetIds.add(numericId);
   def=mainDoc.createElementNS(NS,'sheet');def.setAttribute('name',sheet.name);def.setAttribute('sheetId',String(numericId));def.setAttributeNS(REL,'r:id',relId);
   addRel(relId,'worksheet',path);addType(path,CT+'worksheet+xml');graphChanged=typesChanged=mainChanged=true;
  }
  newPaths.push(path);newDefs.push(def);parts.set(path,sheetOutput(original,prior,generated,i,stylePlan.mapping,stylePlan.dxfMapping,stylePlan.fontMapping));
  const oldSheet=prior?original.document.sheets.find(s=>s.id===prior.id):undefined;
  const oldFilter=oldSheet?.autoFilter?.tableId!==undefined?oldSheet.autoFilter:undefined,newFilter=sheet.autoFilter?.tableId!==undefined?sheet.autoFilter:undefined;
  if(!prior||!same(oldSheet?.charts,sheet.charts)||oldSheet?.name!==sheet.name||!same(oldSheet?.tables,sheet.tables)||!same(oldFilter,newFilter)){
   const previous=prior?(native.chartGraphs.get(prior.id)??native.tableGraphs.get(prior.id)):undefined;
   if(previous){for(const p of previous.parts)parts.delete(p);for(const p of previous.typedParts)removeType(p);typesChanged=true;}
   if(previous||sheet.charts?.length||sheet.tables?.length){
    const graph=createChartGraph(path,sheet.name,sheet.charts??[],parts,prefix=>nextPath(prefix,'.xml'));
    const tables=createTableGraph(path,sheet.tables??[],newFilter,parts,prefix=>nextPath(prefix,'.xml'));
    for(const t of [...graph.types,...tables.types]){addType(t.path,t.type);typesChanged=true;}
    const doc=parseXml(parts.get(path)!),root=doc.documentElement!;
    for(const element of childElements(root).filter(e=>e.localName==='drawing'||e.localName==='tableParts'))root.removeChild(element);
    if(graph.drawing){const node=doc.createElementNS(NS,'drawing');node.setAttributeNS(REL,'r:id','rIdOexDrawing');root.appendChild(node);}
    if(tables.tableParts){const node=parseXml(encoder.encode('<worksheet xmlns="'+NS+'">'+tables.tableParts+'</worksheet>')).documentElement!;root.appendChild(doc.importNode(childElements(node)[0]!,true));}
    parts.set(path,xmlBytes(doc));
   }
  }
 }
 if(pivotsChanged){
  const caches:{cacheId:number;workbookRelId:string}[]=[];
  for(const [i,sheet]of model.sheets.entries())if(sheet.pivot){
   const cacheId=caches.length+1,rid=allocate('rIdOexPivotCache',usedRelIds),graph=createPivotGraph(model,sheet,newPaths[i]!,cacheId,rid,parts,prefix=>nextPath(prefix,'.xml'));
   caches.push(graph);addRel(rid,'pivotCacheDefinition',graph.cachePath);for(const t of graph.types)addType(t.path,t.type);
  }
  const xml=pivotCachesXml(caches);if(xml){const doc=parseXml(encoder.encode('<workbook xmlns="'+NS+'" xmlns:r="'+REL+'">'+xml+'</workbook>'));top.appendChild(mainDoc.importNode(childElements(doc.documentElement!)[0]!,true));}
 }
 if(!same(native.sheetParts.map(x=>x.id),model.sheets.map(x=>x.id))){
  while(sheetList.firstChild)sheetList.removeChild(sheetList.firstChild);
  for(const def of newDefs)sheetList.appendChild(def);mainChanged=true;
  const bookViews=one(childElements(top),'bookViews',false),view=bookViews&&one(childElements(bookViews),'workbookView',false);
  if(view)for(const key of ['activeTab','firstSheet']){
   const oldIndex=Number(get(view,key)??'0'),id=native.sheetParts[oldIndex]?.id,index=model.sheets.findIndex(s=>s.id===id);view.setAttribute(key,String(Math.max(0,index)));
  }
 }
 if(!same(original.document.protection,model.protection)){
  const existing=one(childElements(top),'workbookProtection',false);if(existing)top.removeChild(existing);
  const xml=workbookProtectionXml(model.protection);
  if(xml){const parsed=parseXml(encoder.encode('<workbook xmlns="'+NS+'">'+xml+'</workbook>'));top.insertBefore(mainDoc.importNode(childElements(parsed.documentElement!)[0]!,true),one(childElements(top),'bookViews',false)??sheetList);}
  mainChanged=true;
 }
 if(original.document.dateSystem!==model.dateSystem){
  let pr=one(childElements(top),'workbookPr',false);if(!pr){pr=mainDoc.createElementNS(NS,'workbookPr');top.insertBefore(pr,one(childElements(top),'workbookProtection',false)??one(childElements(top),'bookViews',false)??sheetList);}
  pr.setAttribute('date1904',model.dateSystem==='1904'?'1':'0');mainChanged=true;
 }
 if(filterNames(original.document)!==filterNames(model)){
  const existing=one(childElements(top),'definedNames',false);if(existing)top.removeChild(existing);
  const xml=filterNames(model);
  if(xml){
   const doc=parseXml(encoder.encode('<workbook xmlns="'+NS+'">'+xml+'</workbook>'));
   top.insertBefore(mainDoc.importNode(childElements(doc.documentElement!)[0]!,true),one(childElements(top),'calcPr',false)??null);
  }
  mainChanged=true;
 }
 if(stylePlan.bytes){
  let path=native.stylesPath;
  if(!path){path=nextPath('xl/office-ex-styles-','.xml');addRel(allocate('rIdOexStyles',usedRelIds),'styles',path);addType(path,CT+'styles+xml');graphChanged=typesChanged=true;}
  parts.set(path,stylePlan.bytes);
 }
 // Preserve the existing shared string table and indices. Count is optional
 // and derived; repair it only if the retained t=s references change.
 if(native.sharedPath){
  let references=0;for(const path of newPaths)for(const cell of worksheetCells(parseXml(parts.get(path)!).documentElement!).values())if(get(cell,'t')==='s')references++;
  const sharedDoc=parseXml(parts.get(native.sharedPath)!),shared=sharedDoc.documentElement!;
  if(get(shared,'count')!==undefined&&Number(get(shared,'count'))!==references){shared.removeAttribute('count');parts.set(native.sharedPath,xmlBytes(sharedDoc));}
 }
 // Cell-only edits preserve app.xml byte-for-byte. Structural edits update
 // only the already admitted sheet-title count and title vector.
 const oldNames=original.document.sheets.map(s=>s.name),newNames=model.sheets.map(s=>s.name);
 if(!same(oldNames,newNames)||!same(original.document.definedNames,model.definedNames)||printDefinedNames(original.document)!==printDefinedNames(model))for(const path of native.metadataPaths){
  if(opc.contentTypes.get(path)!=='application/vnd.openxmlformats-officedocument.extended-properties+xml')continue;
  const doc=parseXml(parts.get(path)!),metadata=sheetTitleMetadata(doc.documentElement!,oldNames,original.document);if(!metadata)continue;
  const named=metadata.named,labels=named?(model.definedNames??[]).filter(d=>{
   const ast=parseFormula(d.source);return ast.kind==='reference'||ast.kind==='range';
  }).map(d=>d.sheetId?model.sheets.find(sh=>sh.id===d.sheetId)!.name+'!'+d.name:d.name):[];
  if(named)for(const sh of model.sheets){if(sh.print?.area)labels.push(sh.name+'!Print_Area');if(sh.print?.repeatRows||sh.print?.repeatColumns)labels.push(sh.name+'!Print_Titles');}
  metadata.count.textContent=String(newNames.length);metadata.vector.setAttribute('size',String(newNames.length+labels.length));
  const exemplar=metadata.titles[0]!;
  for(const item of [...metadata.titles,...(named?.titles??[])])metadata.vector.removeChild(item);
  for(const name of [...newNames,...labels]){const item=exemplar.cloneNode(false) as Element;item.textContent=name;metadata.vector.appendChild(item);}
  if(named){
   if(labels.length)named.count.textContent=String(labels.length);
   else{named.heading.removeChild(named.labelPair);named.heading.removeChild(named.countPair);named.heading.setAttribute('size','2');}
  }
  parts.set(path,xmlBytes(doc));
 }
 if(mainChanged)parts.set(main,xmlBytes(mainDoc));if(graphChanged)parts.set(relationFile(main),xmlBytes(relDoc));if(typesChanged)parts.set('[Content_Types].xml',xmlBytes(typesDoc));
 const output=writeZip(parts),checked=openSheetsXlsx(output,model.documentId,model.title);
 requireProfile(same(checked.document,generated.document),'Saved workbook semantic verification failed');
 requireProfile(same(Object.fromEntries(checked.cachedValues),Object.fromEntries(generated.cachedValues)),'Saved formula cache verification failed');
 return output;
}

/** Editable-copy import resolves individual style components independently.
 * Unsupported decoration is a reported approximation, never a whole-file
 * blocker and never silently persisted back to the original workbook. */
export function readRecoverySheetFormatting(opc:OpcPackage,options:ContainerOptions,loss:()=>void):{font:TextStyle;styles:Pick<Cell,'style'|'numberFormat'>[];richFont:(e:Element)=>SheetRichFont}{
 const getPart=(name:string)=>{const rels=(opc.relationships.get(opc.mainPart!)??[]).filter(r=>r.type===REL+'/'+name);requireProfile(rels.length<=1,'Duplicate '+name+' relationship');return rels[0]?.targetPart;};
 let context:ColorContext={};const theme=getPart('theme');if(theme)try{context=readWorkbookTheme(opc.parts.get(theme)!,options);}catch(e){if(!(e instanceof OfficeError))throw e;loss();}
 const path=getPart('styles'),top=path?root(opc.parts.get(path)!,'styleSheet',options):undefined;
 const children=(e:Element|undefined,name:string)=>e?childElements(e).filter(c=>c.namespaceURI===NS&&c.localName===name):[];
 const first=(e:Element|undefined,name:string)=>children(e,name)[0];
 const safe=<T>(fn:()=>T,fallback:T):T=>{try{return fn();}catch(e){if(!(e instanceof OfficeError))throw e;loss();return fallback;}};
 const font=(e:Element|undefined,rich=false):SheetRichFont=>{
  const out:SheetRichFont={};if(!e)return out;
  const name=get(first(e,rich?'rFont':'name')??e,'val'),size=get(first(e,'sz')??e,'val');
  if(name&&name.length<=512&&!/[\x00-\x1f\x7f]/.test(name))out.fontFamily=name;
  if(size!==undefined)out.fontSize=safe(()=>Math.round(decimal(size,.01,1638)*12700),139700);
  for(const [tag,key]of [['b','bold'],['i','italic'],['u','underline']] as const){const p=first(e,tag);if(p){const v=get(p,'val');out[key]=tag==='u'?v!=='none'&&v!=='0'&&v!=='false':safe(()=>flag(v,true),true);}else if(!rich)out[key]=false;}
  const c=first(e,'color');if(c){const color=safe(()=>readRgb(c,context),undefined);if(color)out.color=color;}
  if(childElements(e).some(c=>!['name','rFont','sz','b','i','u','color','family','scheme','charset'].includes(c.localName??'')))loss();
  return out;
 };
 const fonts=children(first(top,'fonts'),'font').map(e=>font(e)),base={fontFamily:'Arial',fontSize:139700,...fonts[0]};
 const fills=children(first(top,'fills'),'fill').map(e=>safe(()=>{const p=first(e,'patternFill');if(!p){loss();return;}const kind=get(p,'patternType')??'none';if(kind==='none'||kind==='gray125')return;if(kind!=='solid'){loss();return;}const fg=first(p,'fgColor');return fg?readRgb(fg,context):undefined;},undefined));
 const borders=children(first(top,'borders'),'border').map(e=>safe(()=>parseBorder(e,context),undefined));
 const formats=new Map(Object.entries(builtins).map(([n,code])=>[Number(n),code]));
 for(const f of children(first(top,'numFmts'),'numFmt')){const n=Number(get(f,'numFmtId')),code=get(f,'formatCode');if(Number.isSafeInteger(n)&&n>=164&&n<=65535&&code&&code.length<=1024)formats.set(n,code);else loss();}
 const xfs=children(first(top,'cellXfs'),'xf'),parents=children(first(top,'cellStyleXfs'),'xf');
 const styles=xfs.map(e=>{
  const parent=parents[Number(get(e,'xfId')??'0')],index=(k:string)=>Number(get(e,k)??(parent?get(parent,k):undefined)??'0');
  const f=fonts[index('fontId')],fill=fills[index('fillId')],border=borders[index('borderId')],style:CellStyle={};
  if(f)for(const key of FONT_KEYS){const value=f[key];if(value!==undefined&&!same(value,base[key]))Object.assign(style,{[key]:value});}
  if(fill)style.fill=fill;if(border)Object.assign(style,border);
  const a=first(e,'alignment')??first(parent,'alignment');
  if(a){const h=get(a,'horizontal'),v=get(a,'vertical');if(h&&['left','right','center','justify'].includes(h))style.alignment=({left:'start',right:'end',center:'center',justify:'justify'} as const)[h as 'left'];else if(h&&h!=='general')loss();
   if(v&&['top','center','bottom'].includes(v))style.verticalAlignment=v as CellStyle['verticalAlignment'];else if(v)loss();
   if(get(a,'wrapText')!==undefined)style.wrapText=safe(()=>flag(get(a,'wrapText')),false);
   if(['textRotation','indent','relativeIndent','shrinkToFit','justifyLastLine','readingOrder'].some(k=>get(a,k)!==undefined&&get(a,k)!=='0'&&get(a,k)!=='false'))loss();
  }
  const n=index('numFmtId'),numberFormat=formats.get(n);if(!numberFormat)loss();
  return {...(Object.keys(style).length?{style}:{}),...(numberFormat&&numberFormat!=='General'?{numberFormat}:{})};
 });
 return {font:base,styles:styles.length?styles:[{}],richFont:e=>font(e,true)};
}

/** Shared native encoding helpers for append-only source-overlay styles.
 * These never modify or interpret unknown source style records. */
export function overlayBuiltInNumberFormat(code:string):number|undefined{
 const key=Object.keys(builtins).find(k=>builtins[Number(k)]===code);return key===undefined?undefined:Number(key);
}
export function overlayCellBorderXml(style:Pick<CellStyle,'border'|'borderEdges'|'diagonalBorder'>):string{return borderXml(style);}
export function overlaySourceBorderSupported(e:Element,opc:OpcPackage,options:ContainerOptions):boolean{
 try{
  const rel=(opc.relationships.get(opc.mainPart!)??[]).find(r=>r.type===REL+'/theme'),context=rel?.targetPart?readWorkbookTheme(opc.parts.get(rel.targetPart)!,options):{};
  const path=(opc.relationships.get(opc.mainPart!)??[]).find(r=>r.type===REL+'/styles')?.targetPart;
  if(path){const top=root(opc.parts.get(path)!,'styleSheet',options),colors=one(childElements(top),'colors',false),indexed=colors&&one(childElements(colors),'indexedColors',false);if(indexed)context.indexed=childElements(indexed).map(e=>readArgb(get(e,'rgb')));}
  parseBorder(e,context);return true;
 }catch(e){if(e instanceof OfficeError&&['unsupported','invalid','limit'].includes(e.code))return false;throw e;}
}
