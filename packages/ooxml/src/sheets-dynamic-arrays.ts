// SPDX-License-Identifier: MIT
/** MS-XLSX 2.2.4.4 / 2.6.208: a closed XLDAPR metadata profile.
 * This is native workbook metadata, not an application-private extension. */
import {OfficeError} from '@office-ex/contracts';
import type {Element} from '@xmldom/xmldom';
import {parseXml,childElements} from './xml.js';
import type {ContainerOptions} from './limits.js';

const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const DA='http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';
const URI='{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}';
export const DYNAMIC_ARRAY_METADATA_REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata';
export const DYNAMIC_ARRAY_METADATA_TYPE='application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
const encoder=new TextEncoder();
function valid(value:unknown,detail:string):asserts value{if(!value)throw new OfficeError('unsupported','XLSX dynamic arrays: '+detail);}
function attributes(node:Element,allowed:readonly string[]):void{
 for(let i=0;i<node.attributes.length;i++){const a=node.attributes.item(i)!;if(a.namespaceURI==='http://www.w3.org/2000/xmlns/')continue;valid(!a.namespaceURI&&allowed.includes(a.name),'Unknown metadata attribute '+a.name);}
 for(let n=node.firstChild;n;n=n.nextSibling)valid(n.nodeType===1||n.nodeType===3&&!(n.nodeValue??'').trim(),'Unexpected metadata text');
}
function children(node:Element,name:string,namespace=NS):Element[]{const all=childElements(node);valid(all.every(e=>e.namespaceURI===namespace&&e.localName===name),'Unknown metadata element');return all;}
function count(node:Element,size:number):void{const n=node.getAttribute('count');valid(n!==null&&/^\d+$/.test(n)&&Number(n)===size,'Metadata count mismatch');}
function bool(value:string|null):boolean{valid(value==='0'||value==='1'||value==='false'||value==='true','Invalid metadata Boolean');return value==='1'||value==='true';}

export function writeDynamicArrayMetadata():Uint8Array{
 return encoder.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
  '<metadata xmlns="'+NS+'" xmlns:xda="'+DA+'"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'+
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="'+URI+'"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>');
}

/** Returns the legal one-based cm indices. Unknown metadata stays protected. */
export function readDynamicArrayMetadata(bytes:Uint8Array,options:ContainerOptions={}):ReadonlySet<number>{
 const root=parseXml(bytes,options).documentElement;valid(root?.namespaceURI===NS&&root.localName==='metadata','Invalid metadata root');attributes(root,[]);
 const all=childElements(root);valid(all.length===3&&all.every(e=>e.namespaceURI===NS)&&all[0]!.localName==='metadataTypes'&&all[1]!.localName==='futureMetadata'&&all[2]!.localName==='cellMetadata','Unsupported metadata graph');
 const types=all[0]!,future=all[1]!,cells=all[2]!;attributes(types,['count']);const defs=children(types,'metadataType');count(types,defs.length);valid(defs.length===1,'Only XLDAPR metadata is editable');
 const def=defs[0]!;const flags=['copy','pasteAll','pasteValues','merge','splitFirst','rowColShift','clearFormats','clearComments','assign','coerce','cellMeta'];attributes(def,['name','minSupportedVersion',...flags]);valid(!childElements(def).length&&def.getAttribute('name')==='XLDAPR'&&bool(def.getAttribute('cellMeta')),'Unsupported metadata type');
 const version=def.getAttribute('minSupportedVersion');valid(version!==null&&/^\d+$/.test(version)&&Number.isSafeInteger(Number(version)),'Invalid metadata version');for(const key of flags)if(def.hasAttribute(key))bool(def.getAttribute(key));
 attributes(future,['name','count']);valid(future.getAttribute('name')==='XLDAPR','Unsupported future metadata type');const blocks=children(future,'bk');count(future,blocks.length);valid(blocks.length>0&&blocks.length<=10000,'Metadata budget exceeded');
 for(const block of blocks){attributes(block,[]);const lists=children(block,'extLst');valid(lists.length===1,'Missing dynamic metadata extension');attributes(lists[0]!,[]);const exts=children(lists[0]!,'ext');valid(exts.length===1,'Unsupported dynamic metadata extensions');const ext=exts[0]!;attributes(ext,['uri']);valid(ext.getAttribute('uri')?.toUpperCase()===URI,'Unknown dynamic metadata extension');const properties=children(ext,'dynamicArrayProperties',DA);valid(properties.length===1,'Missing dynamic properties');const p=properties[0]!;attributes(p,['fDynamic','fCollapsed']);valid(!childElements(p).length&&bool(p.getAttribute('fDynamic'))&&(!p.hasAttribute('fCollapsed')||!bool(p.getAttribute('fCollapsed'))),'Unsupported dynamic properties');}
 attributes(cells,['count']);const records=children(cells,'bk');count(cells,records.length);valid(records.length>0&&records.length<=10000,'Metadata record budget exceeded');
 for(const block of records){attributes(block,[]);const refs=children(block,'rc');valid(refs.length===1,'Unsupported cell metadata combination');const ref=refs[0]!;attributes(ref,['t','v']);valid(!childElements(ref).length&&ref.getAttribute('t')==='1','Invalid dynamic metadata type index');const v=ref.getAttribute('v');valid(v!==null&&/^\d+$/.test(v)&&Number(v)<blocks.length,'Invalid dynamic metadata record index');}
 return new Set(records.map((_,i)=>i+1));
}
