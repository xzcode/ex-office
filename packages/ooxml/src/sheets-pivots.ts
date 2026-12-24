// SPDX-License-Identifier: MIT
/** Bounded SpreadsheetML pivot cache/table profile. Source: ISO 29500-1,
 * Microsoft Learn "Working with PivotTables", not a borrowed editor engine.
 * Import validates the entire admitted graph against its independently
 * recomputed source and output; unknown metadata remains protected. */
import type {Element} from '@xmldom/xmldom';
import {assert,OfficeError} from '@office-ex/contracts';
import type {DeepReadonly,SheetPivot,SheetRange,PivotScalar,SheetsDocument} from '@office-ex/core';
import {projectPivot,validatePivotProfile,columnName,columnNumber,type PivotProjection,type PivotDefinition,type WorkbookSnapshot} from '@office-ex/sheets';
import type {OpcPackage,OpcRelationship} from './opc.js';
import {parseXml,childElements} from './xml.js';
import type {ContainerOptions} from './limits.js';
export const PIVOT_NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const PIVOT_REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG='http://schemas.openxmlformats.org/package/2006/relationships';
const MIME='application/vnd.openxmlformats-officedocument.spreadsheetml.';
const XMLNS='http://www.w3.org/2000/xmlns/';
const DECL='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const encoder=new TextEncoder();
function need(condition:unknown,detail:string):asserts condition{if(!condition)throw new OfficeError('unsupported','XLSX pivot profile: '+detail);}
const esc=(s:string)=>s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');
const attr=(e:Element,key:string)=>e.hasAttribute(key)?e.getAttribute(key)??undefined:undefined;
const relId=(e:Element)=>e.getAttributeNS(PIVOT_REL,'id')??undefined;
export const pivotRelationFile=(path:string)=>{const i=path.lastIndexOf('/');return path.slice(0,i+1)+'_rels/'+path.slice(i+1)+'.rels';};
const ref=(r:DeepReadonly<SheetRange>)=>columnName(r.column)+r.row+':'+columnName(r.column+r.columnCount-1)+(r.row+r.rowCount-1);
const root=(b:Uint8Array,name:string,options:ContainerOptions={})=>{const e=parseXml(b,options).documentElement;need(e?.namespaceURI===PIVOT_NS&&e.localName===name,'Unexpected '+name+' root');return e;};
const one=(e:Element,name:string,required=true)=>{const found=childElements(e).filter(c=>c.namespaceURI===PIVOT_NS&&c.localName===name);need(found.length<=1&&(!required||found.length===1),'Missing/duplicate '+name);return found[0];};
function int(value:string|undefined,min=0,max=2147483647):number{need(value!==undefined&&/^\d+$/.test(value),'Invalid integer');const n=Number(value);need(Number.isSafeInteger(n)&&n>=min&&n<=max,'Integer out of bounds');return n;}
function readRange(value:string|undefined):SheetRange{
 const m=/^([A-Z]{1,3})([1-9]\d*):([A-Z]{1,3})([1-9]\d*)$/.exec(value??'');need(m,'Invalid pivot range');
 const row=Number(m[2]),column=columnNumber(m[1]!),last=Number(m[4]),right=columnNumber(m[3]!);need(last>=row&&right>=column&&last<=1048576&&right<=16384,'Pivot range outside worksheet');return {row,column,rowCount:last-row+1,columnCount:right-column+1};
}
function scalarXml(v:DeepReadonly<PivotScalar>):string{
 if(v.kind==='blank')return '<m/>';
 return '<'+(v.kind==='number'?'n':v.kind==='boolean'?'b':'s')+' v="'+esc(String(v.kind==='boolean'?Number(v.value):v.value))+'"/>';
}
function parseScalar(e:Element):PivotScalar{
 need(e.namespaceURI===PIVOT_NS,'Foreign pivot cache value');
 const v=attr(e,'v');
 switch(e.localName){case 'm':need(v===undefined,'Invalid missing item');return {kind:'blank'};
 case 's':need(v!==undefined,'Missing text item');return {kind:'string',value:v};
 case 'b':need(v==='0'||v==='1','Invalid Boolean item');return {kind:'boolean',value:v==='1'};
 case 'n':need(v!==undefined&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(v)&&Number.isFinite(Number(v)),'Invalid numeric item');return {kind:'number',value:Number(v)};
 default:throw new OfficeError('unsupported','Unsupported pivot cache scalar');}
}
const relationshipXml=(type:string,target:string,id='rId1')=>DECL+'<Relationships xmlns="'+PKG+'"><Relationship Id="'+id+'" Type="'+PIVOT_REL+'/'+type+'" Target="/'+target+'"/></Relationships>';
const axisFields=(p:PivotDefinition)=>new Set([p.rowField,...p.columnField!==undefined?[p.columnField]:[],...p.filterField!==undefined?[p.filterField]:[]]);
/** All axes share their category cache items. Unused fields and measure
 * records retain typed inline values to preserve the underlying records. */
function cacheXml(p:PivotDefinition,projection:PivotProjection,sourceSheetName:string,recordsId:string):string{
 const {source}=projection,axes=axisFields(p);
 const fields=source.headers.map((header,i)=>{
  const values=source.shared[i]!,kinds=new Set(values.map(v=>v.kind)),numbers=values.filter((v):v is Extract<PivotScalar,{kind:'number'}>=>v.kind==='number').map(v=>v.value),shared=axes.has(i)?values:[];
  const flags=' containsSemiMixedTypes="'+Number(kinds.has('string')||kinds.has('blank')||kinds.size>1)+'" containsNonDate="1" containsString="'+Number(kinds.has('string'))+'" containsBlank="'+Number(kinds.has('blank'))+'" containsMixedTypes="'+Number([...kinds].filter(k=>k!=='blank').length>1)+'" containsNumber="'+Number(numbers.length>0)+'" containsInteger="'+Number(numbers.length>0&&numbers.every(Number.isInteger))+'"'+(numbers.length?' minValue="'+Math.min(...numbers)+'" maxValue="'+Math.max(...numbers)+'"':'');
  return '<cacheField name="'+esc(header)+'" numFmtId="0"><sharedItems count="'+shared.length+'"'+flags+'>'+shared.map(scalarXml).join('')+'</sharedItems></cacheField>';
 }).join('');
 return DECL+'<pivotCacheDefinition xmlns="'+PIVOT_NS+'" xmlns:r="'+PIVOT_REL+'" r:id="'+esc(recordsId)+'" saveData="1" refreshOnLoad="0" enableRefresh="1" createdVersion="3" refreshedVersion="3" minRefreshableVersion="3" recordCount="'+source.records.length+'"><cacheSource type="worksheet"><worksheetSource ref="'+ref(p.source)+'" sheet="'+esc(sourceSheetName)+'"/></cacheSource><cacheFields count="'+source.headers.length+'">'+fields+'</cacheFields></pivotCacheDefinition>';
}
function recordsXml(p:PivotDefinition,projection:PivotProjection):string{
 const axes=axisFields(p),{source}=projection;
 return DECL+'<pivotCacheRecords xmlns="'+PIVOT_NS+'" count="'+source.records.length+'">'+source.records.map((record,i)=>'<r>'+record.map((v,j)=>axes.has(j)?'<x v="'+source.indexes[i]![j]+'"/>':scalarXml(v)).join('')+'</r>').join('')+'</pivotCacheRecords>';
}
function tableXml(p:PivotDefinition,projection:PivotProjection,cacheId:number):string{
 const {source}=projection,axis=axisFields(p);
 const fields=source.headers.map((_,i)=>{
  const area=i===p.rowField?'axisRow':i===p.columnField?'axisCol':i===p.filterField?'axisPage':undefined;
  const items=axis.has(i)?'<items count="'+source.shared[i]!.length+'">'+source.shared[i]!.map((_,j)=>'<item x="'+j+'"/>').join('')+'</items>':'';
  return '<pivotField'+(area?' axis="'+area+'"':'')+(i===p.valueField?' dataField="1"':'')+' showAll="0" defaultSubtotal="0" compact="0" outline="0" sortType="manual">'+items+'</pivotField>';
 }).join('');
 const items=(values:readonly number[],withGrand:boolean)=>'<i t="data"><x v="'+values[0]+'"/></i>'+values.slice(1).map(i=>'<i t="data"><x v="'+i+'"/></i>').join('')+(withGrand?'<i t="grand"><x/></i>':'');
 const cols=p.columnField===undefined?'<colItems count="1"><i><x/></i></colItems>':'<colFields count="1"><field x="'+p.columnField+'"/></colFields><colItems count="'+(projection.columnItems.length+1)+'">'+items(projection.columnItems,true)+'</colItems>';
 const page=p.filterField===undefined?'':'<pageFields count="1"><pageField fld="'+p.filterField+'"'+(projection.filterItem!==undefined?' item="'+projection.filterItem+'"':'')+' hier="-1"/></pageFields>';
 return DECL+'<pivotTableDefinition xmlns="'+PIVOT_NS+'" name="'+esc(p.name)+'" cacheId="'+cacheId+'" dataCaption="Values" grandTotalCaption="'+esc(p.totalCaption)+'" rowGrandTotals="1" colGrandTotals="1" compact="0" compactData="0" outline="0" outlineData="0" showDrill="0" createdVersion="3" updatedVersion="3" minRefreshableVersion="3" rowHeaderCaption="'+esc(source.headers[p.rowField]!)+'"'+(p.columnField!==undefined?' colHeaderCaption="'+esc(source.headers[p.columnField]!)+'"':'')+'><location ref="'+ref(projection.table)+'" firstHeaderRow="'+Number(p.columnField!==undefined)+'" firstDataRow="'+(p.columnField===undefined?1:2)+'" firstDataCol="1"'+(p.filterField!==undefined?' rowPageCount="1" colPageCount="1"':'')+'/><pivotFields count="'+source.headers.length+'">'+fields+'</pivotFields><rowFields count="1"><field x="'+p.rowField+'"/></rowFields><rowItems count="'+(projection.rowItems.length+1)+'">'+items(projection.rowItems,true)+'</rowItems>'+cols+page+'<dataFields count="1"><dataField name="'+esc(p.caption)+'" fld="'+p.valueField+'" subtotal="'+p.aggregate+'" showDataAs="normal" baseField="-1" baseItem="1048832"/></dataFields><pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>';
}
export interface PivotGraph {parts:string[];typedParts:string[];owners:string[];cacheRelId:string;cacheId:number}
export function createPivotGraph(document:WorkbookSnapshot,sheet:WorkbookSnapshot['sheets'][number],worksheetPath:string,cacheId:number,workbookRelId:string,parts:Map<string,Uint8Array>,allocate:(prefix:string)=>string):{cachePath:string;cacheId:number;workbookRelId:string;types:{path:string;type:string}[]}{
 const p=sheet.pivot;need(p,'Missing pivot definition');
 const projection=projectPivot(document,p),source=document.sheets.find(s=>s.id===p.sourceSheetId)!;
 const cachePath=allocate('xl/pivotCache/oex-cache-'),recordsPath=allocate('xl/pivotCache/oex-records-'),tablePath=allocate('xl/pivotTables/oex-pivot-');
 const put=(path:string,xml:string)=>parts.set(path,encoder.encode(xml));
 put(cachePath,cacheXml(p,projection,source.name,'rId1'));put(recordsPath,recordsXml(p,projection));put(tablePath,tableXml(p,projection,cacheId));
 put(pivotRelationFile(cachePath),relationshipXml('pivotCacheRecords',recordsPath));
 put(pivotRelationFile(tablePath),relationshipXml('pivotCacheDefinition',cachePath));
 put(pivotRelationFile(worksheetPath),relationshipXml('pivotTable',tablePath));
 return {cachePath,cacheId,workbookRelId,types:[{path:cachePath,type:MIME+'pivotCacheDefinition+xml'},{path:recordsPath,type:MIME+'pivotCacheRecords+xml'},{path:tablePath,type:MIME+'pivotTable+xml'}]};
}
export function pivotCachesXml(caches:readonly {cacheId:number;workbookRelId:string}[]):string{
 return caches.length?'<pivotCaches>'+caches.map(p=>'<pivotCache cacheId="'+p.cacheId+'" r:id="'+esc(p.workbookRelId)+'"/>').join('')+'</pivotCaches>':'';
}
function uniqueRelation(opc:OpcPackage,owner:string,type:string):OpcRelationship{
 const rels=opc.relationships.get(owner)??[],r=rels[0];need(rels.length===1&&r?.type===PIVOT_REL+'/'+type&&r.mode==='Internal'&&r.targetPart&&!r.fragment,'Unsupported pivot relationship graph');return r;
}
function signature(e:Element):unknown{
 need(e.namespaceURI===PIVOT_NS,'Foreign pivot XML element');
 const attrs:Record<string,string>={};
 for(let i=0;i<e.attributes.length;i++){const a=e.attributes.item(i)!;if(a.namespaceURI===XMLNS)continue;attrs[(a.namespaceURI===PIVOT_REL?'r:':a.namespaceURI?'?'+a.namespaceURI+':':'')+a.localName]=a.value;}
 for(let n=e.firstChild;n;n=n.nextSibling)need(n.nodeType===1||n.nodeType===3&&!n.nodeValue?.trim(),'Unexpected pivot XML content');
 return [e.localName,Object.entries(attrs).sort(([a],[b])=>a.localeCompare(b)),childElements(e).map(signature)];
}
function samePart(actual:Element,expected:string,name:string):void{
 const candidate=root(encoder.encode(expected),name);
 need(JSON.stringify(signature(actual))===JSON.stringify(signature(candidate)),'Unsupported '+name+' markup or stale cache');
}
export function readPivotGraphs(opc:OpcPackage,main:string,cacheRoot:Element|undefined,document:SheetsDocument,sheets:readonly {id:string;path:string}[],expected:Set<string>,options:ContainerOptions={}):Map<string,PivotGraph>{
 const result=new Map<string,PivotGraph>(),cacheById=new Map<number,{path:string;rid:string}>(),wrels=opc.relationships.get(main)??[];
 if(cacheRoot){
  need(!Array.from({length:cacheRoot.attributes.length},(_,i)=>cacheRoot.attributes.item(i)!).some(a=>a.namespaceURI!==XMLNS),'Unexpected pivotCaches attributes');
  for(const e of childElements(cacheRoot)){
   need(e.namespaceURI===PIVOT_NS&&e.localName==='pivotCache'&&!childElements(e).length,'Unsupported pivot cache registry');
   const id=int(attr(e,'cacheId'),1),rid=relId(e),r=wrels.find(x=>x.id===rid&&x.type===PIVOT_REL+'/pivotCacheDefinition');
   need(r?.targetPart&&!cacheById.has(id),'Invalid workbook cache reference');
   const entries=Array.from({length:e.attributes.length},(_,i)=>e.attributes.item(i)!).filter(a=>a.namespaceURI!==XMLNS);need(entries.length===2,'Unexpected pivot cache attributes');
   cacheById.set(id,{path:r.targetPart,rid:r.id});
  }
 }
 need(cacheById.size<=8&&cacheById.size===wrels.filter(r=>r.type===PIVOT_REL+'/pivotCacheDefinition').length,'Unreferenced pivot cache');
 const usedCaches=new Set<number>();
 for(const s of sheets){
  if(!(opc.relationships.get(s.path)??[]).some(r=>r.type===PIVOT_REL+'/pivotTable'))continue;
  const sheet=document.sheets.find(sh=>sh.id===s.id)!,rel=uniqueRelation(opc,s.path,'pivotTable'),tablePath=rel.targetPart!;
  const table=root(opc.parts.get(tablePath)!,'pivotTableDefinition',options),cacheId=int(attr(table,'cacheId'),1),registered=cacheById.get(cacheId);
  need(registered&&!usedCaches.has(cacheId),'Shared or missing pivot cache outside profile');usedCaches.add(cacheId);
  const cacheRel=uniqueRelation(opc,tablePath,'pivotCacheDefinition');need(cacheRel.targetPart===registered.path,'Pivot cache relationship mismatch');
  const cachePath=registered.path,cache=root(opc.parts.get(cachePath)!,'pivotCacheDefinition',options),recordsRel=uniqueRelation(opc,cachePath,'pivotCacheRecords');
  need(relId(cache)===recordsRel.id,'Cache records relationship mismatch');
  const recordsPath=recordsRel.targetPart!,records=root(opc.parts.get(recordsPath)!,'pivotCacheRecords',options);
  need(!(opc.relationships.get(recordsPath)??[]).length,'Unexpected cache record dependency');
  const cacheSource=one(cache,'cacheSource')!;need(attr(cacheSource,'type')==='worksheet','External pivot source');
  const source=one(cacheSource,'worksheetSource')!,src=document.sheets.find(sh=>sh.name===attr(source,'sheet'));need(src,'Unknown pivot source sheet');
  const sourceRange=readRange(attr(source,'ref')),location=one(table,'location')!,tableRange=readRange(attr(location,'ref'));
  const rowFields=one(table,'rowFields')!,rowChildren=childElements(rowFields),colFields=one(table,'colFields',false),colChildren=colFields?childElements(colFields):[];
  const pages=one(table,'pageFields',false),pageChildren=pages?childElements(pages):[],data=one(table,'dataFields')!,dataChildren=childElements(data);
  need(rowChildren.length===1&&colChildren.length<=1&&pageChildren.length<=1&&dataChildren.length===1,'Multi-field pivot outside profile');
  const rowField=int(attr(rowChildren[0]!,'x'),0,sourceRange.columnCount-1),columnField=colChildren.length?int(attr(colChildren[0]!,'x'),0,sourceRange.columnCount-1):undefined,filterField=pageChildren.length?int(attr(pageChildren[0]!,'fld'),0,sourceRange.columnCount-1):undefined;
  const dataField=dataChildren[0]!,valueField=int(attr(dataField,'fld'),0,sourceRange.columnCount-1),aggregate=attr(dataField,'subtotal') as SheetPivot['aggregate'];
  const name=attr(table,'name'),caption=attr(dataField,'name'),totalCaption=attr(table,'grandTotalCaption');need(name&&caption&&totalCaption,'Missing pivot labels');
  let filterValue:PivotScalar|undefined;
  if(filterField!==undefined&&attr(pageChildren[0]!,'item')!==undefined){
   const fields=childElements(one(cache,'cacheFields')!),field=fields[filterField];need(field,'Missing report-filter cache field');
   const shared=one(field,'sharedItems')!,values=childElements(shared),i=int(attr(pageChildren[0]!,'item'),0,values.length-1);
   filterValue=parseScalar(values[i]!);
  }
  const page=filterField===undefined?0:2,p:SheetPivot={name,sourceSheetId:src.id,source:sourceRange,rowField,...columnField!==undefined?{columnField}:{},valueField,aggregate,...filterField!==undefined?{filterField}:{},...filterValue!==undefined?{filterValue}:{},caption,totalCaption,allCaption:'(All)',blankCaption:'(blank)',output:{...tableRange,row:tableRange.row-page,rowCount:tableRange.rowCount+page}};
  const projection=projectPivot(document,p);
  // Full semantic whitelist: only the emitted bounded standard profile.
  // Attribute order/prefix/empty-element spelling are irrelevant. Do not
  // admit a producer's unknown defaults and then lose them on refresh.
  samePart(cache,cacheXml(p,projection,src.name,recordsRel.id),'pivotCacheDefinition');
  samePart(records,recordsXml(p,projection),'pivotCacheRecords');
  samePart(table,tableXml(p,projection,cacheId),'pivotTableDefinition');
  sheet.pivot=p;
  const typedParts=[tablePath,cachePath,recordsPath],parts=[...typedParts,pivotRelationFile(s.path),pivotRelationFile(tablePath),pivotRelationFile(cachePath)];
  for(const [i,path]of typedParts.entries())need(opc.contentTypes.get(path)===MIME+['pivotTable','pivotCacheDefinition','pivotCacheRecords'][i]+'+xml','Invalid pivot content type');
  for(const path of parts){need(opc.parts.has(path)&&(path===cachePath||!expected.has(path)),'Missing or aliased pivot part');expected.add(path);}
  result.set(s.id,{parts,typedParts,owners:[s.path,tablePath,cachePath],cacheRelId:registered.rid,cacheId});
 }
 need(usedCaches.size===cacheById.size,'Unused pivot cache');
 validatePivotProfile(document);
 return result;
}
/** Determine whether the native graph needs regeneration, independent of
 * irrelevant style/unrelated cell changes and destination sheet ordering. */
export function pivotSignature(document:WorkbookSnapshot):unknown{
 return document.sheets.filter(s=>s.pivot).map(s=>{const p=s.pivot!,source=document.sheets.find(sh=>sh.id===p.sourceSheetId)!;return [s.id,p,source.name,projectPivot(document,p).source.records];}).sort((a,b)=>String(a[0]).localeCompare(String(b[0])));
}
