// SPDX-License-Identifier: MIT
/** Inert, source-owned embedded XLSX with an inline VML raster preview.
 * Only a closed, bounded object profile is represented. The renderer gets
 * no OLE or VML markup and never receives the embedded workbook bytes.
 */
import {XMLSerializer,type Element} from '@xmldom/xmldom';
import {OfficeError,EMU_PER_TWIP} from '@office-ex/contracts';
import type {Inline,DeepReadonly} from '@office-ex/core';
import {openOpc} from './opc.js';
import {parseXml} from './xml.js';
import {checkCancelled,type ContainerOptions} from './limits.js';
import type {MediaGraph} from './writer-docx-images.js';
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const V='urn:schemas-microsoft-com:vml',O='urn:schemas-microsoft-com:office:office';
const NS='http://www.w3.org/2000/xmlns/';
const W14='http://schemas.microsoft.com/office/word/2010/wordml';
export const EMBEDDED_XLSX_TYPE='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
type ImageInline=Extract<Inline,{type:'image'}>;
export type EmbeddedWorkbookSource={xml:string;previewRel:string;resourceId:string;width:number;height:number};
function valid(value:unknown,detail:string):asserts value{if(!value)throw new OfficeError('unsupported','DOCX embedded workbook profile: '+detail);}
export function validateEmbeddedWorkbookPackage(bytes:Uint8Array,options:ContainerOptions):number{
  valid(bytes.length>0&&bytes.length<=8*1024*1024,'Workbook byte budget');
  const pkg=openOpc(bytes,{...options,limits:{...options.limits,maxTotalBytes:Math.min(options.limits?.maxTotalBytes??32*1024*1024,32*1024*1024)}});
  valid(pkg.kind==='xlsx'&&!pkg.hasMacros&&!pkg.hasSignatures&&!pkg.externalRelationships,'Expected passive unlinked unsigned XLSX');
  let expanded=0;
  for(const [path,type] of pkg.contentTypes){
    checkCancelled(options);
    valid(!/(?:activeX|oleObject|vbaProject|macroEnabled|macrosheet|externalLink|application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.sheet$)/i.test(type),'Nested active content or workbook package');
    valid(!/(?:^|\/)(?:activeX|embeddings|externalLinks|controls)(?:\/|$)/i.test(path),'Nested active part');
    expanded+=pkg.parts.get(path)?.length??0;
  }
  for(const rels of pkg.relationships.values())for(const rel of rels){
    checkCancelled(options);
    valid(rel.mode==='Internal'&&!rel.fragment&&!/(?:\/(?:package|oleObject|control|activeXControl|activeXControlBinary|externalLink|vbaProject|attachedTemplate|externalLinkPath))$/i.test(rel.type),'Nested active relationship');
  }
  return expanded;
}
function is(e:Element,ns:string,name:string){return e.namespaceURI===ns&&e.localName===name;}
function children(e:Element):Element[]{
  const c:Element[]=[];for(let n=e.firstChild;n;n=n.nextSibling){if(n.nodeType===1)c.push(n as Element);else valid(n.nodeType===3&&!(n.nodeValue??'').trim(),'Unexpected object content');}return c;
}
function attrs(e:Element,allowed:readonly string[]){
  for(let i=0;i<e.attributes.length;i++){
    const a=e.attributes.item(i)!;if(a.namespaceURI===NS)continue;
    const k=a.namespaceURI===R?'r:'+a.localName:a.namespaceURI===W?'w:'+a.localName:a.namespaceURI===W14?'w14:'+a.localName:a.namespaceURI===O?'o:'+a.localName:a.namespaceURI===V?'v:'+a.localName:a.namespaceURI?'?'+a.name:a.name;
    valid(allowed.includes(k)&&a.value.length<=512&&!/[\x00-\x1f\x7f]/.test(a.value),'Unsupported object attribute '+k);
  }
}
function stableId(s:string|null):s is string{return !!s&&/^[A-Za-z0-9_][A-Za-z0-9_.:-]{0,127}$/.test(s)&&!['__proto__','prototype','constructor'].includes(s);}
function geometry(style:string|null):{width:number;height:number}{
  const parsed=new Map<string,number>();
  for(const part of (style??'').split(';').map(s=>s.trim()).filter(Boolean)){
    // Common producer writes these inert zero-percent hints twice.
    if(/^mso-(?:width|height)-percent\s*:\s*0$/i.test(part))continue;
    const m=/^(width|height)\s*:\s*(\d{1,4}(?:\.\d{1,6})?)pt$/i.exec(part);
    valid(m&&!parsed.has(m[1]!.toLowerCase()),'Only inline point-sized preview geometry is supported');
    const emu=Math.round(Number(m[2])*20*EMU_PER_TWIP);valid(emu>0&&emu<=100_000_000,'Preview geometry bounds');parsed.set(m[1]!.toLowerCase(),emu);
  }
  const width=parsed.get('width'),height=parsed.get('height');valid(width&&height,'Explicit preview width and height required');return {width,height};
}
/** Only the known stock rectangular picture shape template is admitted.
 * Its formula strings are compared, never evaluated or sent to the renderer. */
function readStockPictureTemplate(template:Element,graph:MediaGraph):void{
 const exact=(e:Element,ns:string,name:string,expected:Record<string,string>)=>{
  valid(is(e,ns,name),'Unsupported VML template element');attrs(e,Object.keys(expected));
  for(const [key,value]of Object.entries(expected)){const actual=key.startsWith('o:')?e.getAttributeNS(O,key.slice(2)):key.startsWith('v:')?e.getAttributeNS(V,key.slice(2)):e.getAttribute(key);
   valid(actual===value||(key==='o:spt'&&actual==='75.0'),'Unsupported stock VML template attribute');}
 };
 valid(!graph.embeddedShapeType,'Duplicate VML picture template');
 exact(template,V,'shapetype',{id:'_x0000_t75',coordsize:'21600,21600','o:spt':'75','o:preferrelative':'t',path:'m@4@5l@4@11@9@11@9@5xe',filled:'f',stroked:'f'});
 const c=children(template);valid(c.length===4,'Unexpected VML template children');
 exact(c[0]!,V,'stroke',{joinstyle:'miter'});valid(!children(c[0]!).length,'Nested VML stroke');
 exact(c[1]!,V,'formulas',{});const formulas=children(c[1]!);
 const expected=['if lineDrawn pixelLineWidth 0','sum @0 1 0','sum 0 0 @1','prod @2 1 2','prod @3 21600 pixelWidth','prod @3 21600 pixelHeight','sum @0 0 1','prod @6 1 2','prod @7 21600 pixelWidth','sum @8 21600 0','prod @7 21600 pixelHeight','sum @10 21600 0'];
 valid(formulas.length===expected.length,'Invalid stock formula count');
 for(const [i,f]of formulas.entries()){exact(f,V,'f',{eqn:expected[i]!});valid(!children(f).length,'Nested VML formula');}
 exact(c[2]!,V,'path',{gradientshapeok:'t','o:connecttype':'rect','o:extrusionok':'f'});valid(!children(c[2]!).length,'Nested VML path');
 exact(c[3]!,O,'lock',{'v:ext':'edit',aspectratio:'t'});valid(!children(c[3]!).length,'Nested VML lock');
 graph.embeddedShapeType='_x0000_t75';
}
export function readEmbeddedWorkbook(object:Element,graph:MediaGraph,id:string):ImageInline{
  valid(is(object,W,'object'),'Expected object');attrs(object,['w:dxaOrig','w:dyaOrig','w14:anchorId']);
  for(const key of ['dxaOrig','dyaOrig'])if(object.hasAttributeNS(W,key)){const x=object.getAttributeNS(W,key)!;valid(/^\d{1,7}$/.test(x)&&Number(x)>0&&Number(x)<=1_000_000,'Invalid original object geometry');}
  if(object.hasAttributeNS(W14,'anchorId'))valid(/^[0-9a-f]{8}$/i.test(object.getAttributeNS(W14,'anchorId')!),'Invalid anchor ID');
  const c=children(object);const template=c[0]&&is(c[0],V,'shapetype')?c.shift():undefined;if(template)readStockPictureTemplate(template,graph);valid(c.length===2&&is(c[0]!,V,'shape')&&is(c[1]!,O,'OLEObject'),'Expected one inline raster shape and one embedded object');
  const shape=c[0]!,ole=c[1]!;
  attrs(shape,['id','style','type','o:ole']);const shapeId=shape.getAttribute('id');const type=shape.getAttribute('type');if(type!==null)valid(graph.embeddedShapeType&&type==='#'+graph.embeddedShapeType,'Unresolved VML picture template');if(template)valid(type!==null,'Unused VML picture template');
  if(shapeId!==null)valid(stableId(shapeId),'Invalid preview shape ID');
  if(shape.hasAttributeNS(O,'ole'))valid(['','t','true','1'].includes(shape.getAttributeNS(O,'ole')!),'Unsupported preview object flag');
  const {width,height}=geometry(shape.getAttribute('style'));
  const items=children(shape);valid(items.length===1&&is(items[0]!,V,'imagedata'),'Expected one raster preview');const preview=items[0]!;
  attrs(preview,['r:id','o:title']);valid(children(preview).length===0,'Unexpected raster preview content');
  attrs(ole,['Type','ProgID','DrawAspect','ShapeID','ObjectID','r:id']);valid(children(ole).length===0,'Unexpected OLE child');
  valid(ole.getAttribute('Type')==='Embed'&&ole.getAttribute('ProgID')==='Excel.Sheet.12'&&['Icon','Content'].includes(ole.getAttribute('DrawAspect')??''),'Only embedded Excel.Sheet.12 objects');
  if(ole.hasAttribute('ShapeID'))valid(shapeId!==null&&ole.getAttribute('ShapeID')===shapeId,'Mismatched preview shape identity');
  if(ole.hasAttribute('ObjectID'))valid(stableId(ole.getAttribute('ObjectID')),'Invalid object identity');
  const workbook=ole.getAttributeNS(R,'id'),previewRel=preview.getAttributeNS(R,'id');
  valid(stableId(workbook)&&graph.embeddedPackages.has(workbook)&&!graph.embeddedObjects.has(workbook),'Missing or reused workbook relationship');
  valid(stableId(previewRel),'Missing preview relationship');const resourceId=graph.byRelationship.get(previewRel);valid(resourceId,'Missing raster preview');
  const xml=new XMLSerializer().serializeToString(object);valid(xml.length<=8192,'Object XML budget');
  parseXml(xml); // validate the standalone source-owned subtree and namespaces
  graph.embeddedObjects.set(workbook,{xml,previewRel,resourceId,width,height});
  graph.usedEmbeddedPreviews.add(previewRel);
  return {id,type:'image',resourceId,width,height,nativeEmbeddedWorkbookId:workbook};
}
export function writeEmbeddedWorkbook(image:DeepReadonly<ImageInline>,source:ReadonlyMap<string,EmbeddedWorkbookSource>):string{
  const id=image.nativeEmbeddedWorkbookId;valid(id,'Missing workbook identity');const o=source.get(id);
  valid(o&&o.resourceId===image.resourceId&&o.width===image.width&&o.height===image.height&&!image.drawingName&&!image.pictureName,'Embedded workbook cannot be synthesized, resized or detached from its authorized source');
  return o.xml;
}
