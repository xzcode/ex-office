// SPDX-License-Identifier: MIT
/** Source-backed edits for recovered ordinary Office documents.
 * The renderer supplies only a validated editor model. The verifier
 * reconstructs its own projection and source addresses from authorized bytes.
 * No unrecognized XML is exposed as an executable model or regenerated.
 */
import type {Document,Element} from '@xmldom/xmldom';
import {OfficeError,assertCellAddress,assertUnicode,graphemeBoundaries} from '@office-ex/contracts';
import {validateDocument,splitSlideParagraphs,type OfficeDocument,type SheetsDocument,type Cell,type CellValue,type SlidesDocument,type WriterDocument,type Paragraph,type TextRun,type Shape,type DeepReadonly} from '@office-ex/core';
import {columnName,columnNumber} from '@office-ex/sheets';
import {openOpc,writeOpc,type OpcPackage} from './opc.js';
import {parseXml,serializeXml,childElements} from './xml.js';
import {recoverEditableOffice} from './office-recovery.js';
import {openCompatibleOfficeValues,saveCompatibleOfficeValues,type CompatibleOfficeView} from './office-compatible-values.js';
import {openWriterDocxCompatibility,saveWriterDocxCompatibility,type CompatDocxView,type CompatParagraph} from './writer-docx-compat.js';
import {bytesEqual,checkCancelled,type ContainerOptions} from './limits.js';
import {SheetOverlayStyles,normalizeOverlayCellStyle} from './sheet-overlay-styles.js';

const S='http://schemas.openxmlformats.org/spreadsheetml/2006/main',P='http://schemas.openxmlformats.org/presentationml/2006/main',A='http://schemas.openxmlformats.org/drawingml/2006/main',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',MC='http://schemas.openxmlformats.org/markup-compatibility/2006',XML='http://www.w3.org/XML/1998/namespace',X='http://schemas.microsoft.com/office/spreadsheetml/';
const MAX=32*1024*1024;
const fail=(message:string,code:'unsupported'|'invalid'|'unsafe'|'limit'='unsupported'):never=>{throw new OfficeError(code,'Source-format editing: '+message);};
function need(value:unknown,message:string,code:'unsupported'|'invalid'|'unsafe'|'limit'='unsupported'):asserts value{if(!value)fail(message,code);}
const is=(e:Element,ns:string,name:string)=>e.namespaceURI===ns&&e.localName===name;
const select=(e:Element|undefined,ns:string,name:string)=>e?childElements(e).filter(c=>is(c,ns,name)):[];
function one(e:Element|undefined,ns:string,name:string,required=false){const nodes=select(e,ns,name);need(nodes.length<=1&&(!required||nodes.length===1),'Invalid '+name+' cardinality','invalid');return nodes[0];}
const attr=(e:Element|undefined,k:string)=>e?.hasAttribute(k)?e.getAttribute(k)??undefined:undefined;
const canonical=(v:unknown):string=>v===undefined?'undefined':v===null||typeof v!=='object'?JSON.stringify(v):Array.isArray(v)?'['+v.map(canonical).join(',')+']':'{'+Object.entries(v).filter(([,v])=>v!==undefined).sort(([a],[b])=>a.localeCompare(b)).map(([k,v])=>JSON.stringify(k)+':'+canonical(v)).join(',')+'}';
const same=(a:unknown,b:unknown)=>canonical(a)===canonical(b);
const scalar=(e:Element)=>{need(!childElements(e).length,'Nested scalar value','invalid');return e.textContent??'';};
const encode=(s:string)=>s.replace(/_x[0-9a-f]{4}_/gi,m=>'_x005F_'+m.slice(1));
const address=(s:string|undefined)=>{const m=/^([A-Z]{1,3})([1-9]\d*)$/.exec(s??'');need(m,'Invalid cell coordinate','invalid');const r=Number(m[2]),c=columnNumber(m[1]!);assertCellAddress(r,c);return {r,c,key:r+':'+c};};
function root(pkg:OpcPackage,path:string,ns:string,name:string,options:ContainerOptions){const b=pkg.parts.get(path);need(b,'Missing source part','invalid');const doc=parseXml(b,options);need(doc.documentElement&&is(doc.documentElement,ns,name),'Invalid source root','invalid');return doc;}
function relation(pkg:OpcPackage,owner:string,id:string|undefined,type:string){const rs=(pkg.relationships.get(owner)??[]).filter(r=>r.id===id&&r.type===R+'/'+type);need(rs.length===1&&rs[0]!.mode==='Internal'&&rs[0]!.targetPart&&!rs[0]!.fragment,'Invalid source relationship','invalid');return rs[0]!.targetPart!;}
function related(pkg:OpcPackage,owner:string,type:string){const rs=(pkg.relationships.get(owner)??[]).filter(r=>r.type===R+'/'+type);need(rs.length<=1,'Ambiguous source relationship','invalid');return rs.length?relation(pkg,owner,rs[0]!.id,type):undefined;}
function passiveWorkbookMetadata(e:Element):boolean{
 // These are capabilities and bookkeeping, not formula/data dependencies.
 // The complete original markup is retained, including producer attributes.
 if(is(e,X+'2014/revision','revisionPtr'))return attr(e,'revIDLastSave')==='0'&&!childElements(e).length&&!e.textContent?.trim();
 if(is(e,MC,'AlternateContent')){
  const choices=childElements(e);return choices.length>0&&choices.every(choice=>choice.namespaceURI===MC&&['Choice','Fallback'].includes(choice.localName??'')&&childElements(choice).every(c=>is(c,X+'2010/11/ac','absPath')&&!childElements(c).length&&!c.textContent?.trim()));
 }
 if(is(e,S,'extLst'))return childElements(e).every(ext=>is(ext,S,'ext')&&childElements(ext).length>0&&childElements(ext).every(c=>{
  if(is(c,X+'2010/11/main','workbookPr'))return !childElements(c).length&&Array.from({length:c.attributes.length},(_,i)=>c.attributes.item(i)!).every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||(!a.namespaceURI&&a.localName==='chartTrackingRefBase'));
  if(is(c,X+'2018/calcfeatures','calcFeatures'))return childElements(c).every(f=>is(f,X+'2018/calcfeatures','feature')&&!childElements(f).length&&/^microsoft\.com:[A-Za-z0-9_]{1,80}$/.test(attr(f,'name')??''));
  return false;
 }));
 return false;
}
interface GridSource{pkg:OpcPackage;shared?:{path:string;doc:Document;entries:Element[]};sheets:{path:string;doc:Document;cells:Map<string,Element>}[]}
function gridSource(bytes:Uint8Array,options:ContainerOptions):GridSource{
 const pkg=openOpc(bytes,options);need(pkg.kind==='xlsx'&&pkg.mainPart&&pkg.conformance==='transitional'&&!pkg.hasMacros&&!pkg.hasSignatures&&!pkg.externalRelationships,'Unsafe source workbook','unsafe');
 // Analyze the actual graph, not formatting vocabulary. Cell-only writes
 // never modify styles/theme or follow printer settings. Formula, validation,
 // chart, table, external, pivot and unknown dependent graphs stay copy-only.
 const main=pkg.mainPart,passive=new Set([R+'/officeDocument',R+'/extended-properties',R+'/worksheet',R+'/styles',R+'/sharedStrings',R+'/theme',R+'/printerSettings','http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties']);
 const referenced=new Set(['[Content_Types].xml','_rels/.rels',main]);
 for(const [owner,rels]of pkg.relationships){
  checkCancelled(options);if(owner){referenced.add(owner);const i=owner.lastIndexOf('/');referenced.add(owner.slice(0,i+1)+'_rels/'+owner.slice(i+1)+'.rels');}
  for(const rel of rels){need(passive.has(rel.type)&&rel.mode==='Internal'&&rel.targetPart&&!rel.fragment,'Dependent workbook graph');referenced.add(rel.targetPart);}
 }
 need([...pkg.parts.keys()].every(p=>referenced.has(p)),'Unknown workbook package part');
 const workbook=root(pkg,main,S,'workbook',options).documentElement!;
 const allowed=['fileVersion','workbookPr','bookViews','sheets','calcPr','definedNames','workbookProtection'];
 for(const c of childElements(workbook)){
  if(is(c,S,'definedNames')||is(c,S,'workbookProtection'))need(!c.attributes.length&&!childElements(c).length&&!c.textContent?.trim(),'Dependent or protected workbook');
  else if(c.namespaceURI===S&&allowed.includes(c.localName??'')){
   const permitted=c.localName==='bookViews'?['workbookView']:c.localName==='sheets'?['sheet']:[];
   need(childElements(c).every(n=>n.namespaceURI===S&&permitted.includes(n.localName??'')&&!childElements(n).length),'Unclassified workbook child');
  }else need(passiveWorkbookMetadata(c),'Unclassified workbook dependency');
 }
 const sharedPath=related(pkg,main,'sharedStrings'),shared=sharedPath?{path:sharedPath,doc:root(pkg,sharedPath,S,'sst',options),entries:[] as Element[]}:undefined;
 if(shared){shared.entries=select(shared.doc.documentElement!,S,'si');need(shared.entries.length<=100000,'Shared string budget','limit');}
 const defs=select(one(workbook,S,'sheets',true),S,'sheet'),sheets:GridSource['sheets']=[],used=new Set<string>();let count=0;
 need(defs.length>0&&defs.length<=128,'Worksheet budget','limit');
 for(const def of defs){
  need((attr(def,'state')??'visible')==='visible','Hidden worksheet requires the explicit editable-copy path');
  const path=relation(pkg,main,def.getAttributeNS(R,'id')??undefined,'worksheet');need(!used.has(path),'Duplicate sheet','invalid');used.add(path);
  const doc=root(pkg,path,S,'worksheet',options),ws=doc.documentElement!,data=one(ws,S,'sheetData',true)!;
  const safeElements=['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','mergeCells','phoneticPr','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','conditionalFormatting'];
  need(childElements(ws).every(e=>e.namespaceURI===S&&safeElements.includes(e.localName??'')),'Worksheet contains a dependent or protected feature');
  for(const group of select(ws,S,'conditionalFormatting'))for(const rule of childElements(group))need(is(rule,S,'cfRule')&&attr(rule,'type')==='cellIs'&&select(rule,S,'formula').every(f=>/^-?\d+(?:\.\d+)?$/.test(scalar(f))),'Dependent conditional formatting');
  const stack=[ws];while(stack.length){const e=stack.pop()!;need(e.namespaceURI===S,'Foreign worksheet extension requires editable copy');need(!['f','dataValidation','autoFilter','sortState','tablePart','pivotTable','extLst','sheetProtection','protectedRanges'].includes(e.localName??''),'Dependent worksheet content');stack.push(...childElements(e));}
  const cells=new Map<string,Element>(),rows=new Set<number>();let lastRow=0;
  for(const row of childElements(data)){
   checkCancelled(options);need(is(row,S,'row'),'Invalid row node','invalid');const rn=Number(attr(row,'r'));need(Number.isSafeInteger(rn)&&rn>=1&&rn<=1048576&&!rows.has(rn),'Invalid or duplicate row','invalid');rows.add(rn);need(rn>lastRow,'Unordered source rows');lastRow=rn;let lastColumn=0;
   for(const c of childElements(row)){
    need(is(c,S,'c')&&++count<=100000,'Invalid cell or cell budget');const pos=address(attr(c,'r'));need(pos.r===rn&&!cells.has(pos.key),'Duplicate or misplaced cell','invalid');need(pos.c>lastColumn,'Unordered source cells');lastColumn=pos.c;
    need(!one(c,S,'f'),'Formula dependencies require the native calculation adapter');
    if(attr(c,'t')==='s'){const v=one(c,S,'v',true)!,n=Number(scalar(v));need(shared&&Number.isSafeInteger(n)&&n>=0&&n<shared.entries.length,'Invalid shared string reference','invalid');}
    cells.set(pos.key,c);
   }
  }
  sheets.push({path,doc,cells});
 }
 need(sheets.length===(pkg.relationships.get(main)??[]).filter(r=>r.type===R+'/worksheet').length,'Unreferenced worksheet');
 return {pkg,shared,sheets};
}
function cellRest(cell:DeepReadonly<Cell>|undefined){if(!cell)return {};const {value,...rest}=cell;return rest;}
function scalarValue(value:DeepReadonly<CellValue>):asserts value is DeepReadonly<Exclude<CellValue,{kind:'formula'}>>{
 need(['blank','string','number','boolean','error'].includes(value.kind),'Only ordinary scalar values are source-editable');
 if(value.kind==='string'){assertUnicode(value.value);need(value.value.length<=32767&&!/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/u.test(value.value),'Invalid string value','invalid');}
 if(value.kind==='number')need(Number.isFinite(value.value),'Nonfinite value','invalid');
}
function setScalar(cell:Element,value:DeepReadonly<CellValue>,source:GridSource):void{
 scalarValue(value);const doc=cell.ownerDocument!,oldType=attr(cell,'t')??'n';
 need(Array.from({length:cell.attributes.length},(_,i)=>cell.attributes.item(i)!).every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&['r','s','t'].includes(a.localName??'')),'Cell metadata must remain locked');
 need(childElements(cell).every(e=>is(e,S,'v')||is(e,S,'is')),'Cell contains non-scalar markup');
 const oldV=one(cell,S,'v'),oldInline=one(cell,S,'is');
 let stringSource:Element|undefined=oldInline;
 if(oldType==='s')stringSource=source.shared!.entries[Number(scalar(oldV!))];
 if(stringSource)need(childElements(stringSource).every(e=>is(e,S,'t')||is(e,S,'phoneticPr')),'Rich or annotated source string needs a dedicated edit');
 const phonetic=one(stringSource,S,'phoneticPr');if(phonetic)need(!childElements(phonetic).length&&['noConversion',undefined].includes(attr(phonetic,'type')),'Phonetic content requires a dedicated edit');
 while(cell.firstChild)cell.removeChild(cell.firstChild);cell.removeAttribute('t');
 if(value.kind==='blank')return;
 if(value.kind==='string'){
  cell.setAttribute('t','inlineStr');const inline=doc.createElementNS(S,'is'),t=doc.createElementNS(S,'t');t.setAttributeNS(XML,'xml:space','preserve');t.textContent=encode(value.value);inline.appendChild(t);if(phonetic)inline.appendChild(doc.importNode(phonetic,true));cell.appendChild(inline);return;
 }
 if(value.kind==='boolean')cell.setAttribute('t','b');else if(value.kind==='error')cell.setAttribute('t','e');
 const v=doc.createElementNS(S,'v');v.textContent=value.kind==='boolean'?(value.value?'1':'0'):String(value.value);cell.appendChild(v);
}
function gridComparable(model:DeepReadonly<SheetsDocument>){
 return {...model,sheets:model.sheets.map(s=>({...s,cells:Object.fromEntries(Object.entries(s.cells).map(([k,c])=>[k,{value:c.value,...normalizeOverlayCellStyle(model,c)}] as const).filter(([,c])=>c.value.kind!=='blank'||Object.keys(c).length>1))}))};
}
function gridSave(bytes:Uint8Array,base:SheetsDocument,next:SheetsDocument,options:ContainerOptions):Uint8Array{
 const source=gridSource(bytes,options);
 need(same({...base,sheets:base.sheets.map(({cells,...s})=>s)},{...next,sheets:next.sheets.map(({cells,...s})=>s)}),'Formatting or workbook structure changed; save an editable copy instead');
 const replacements=new Map<string,Uint8Array>();let styles:SheetOverlayStyles|undefined;
 for(const [index,sheet]of base.sheets.entries()){
  const after=next.sheets[index]!,native=source.sheets[index]!;let changed=false;
  for(const key of new Set([...Object.keys(sheet.cells),...Object.keys(after.cells)])){
   const a=sheet.cells[key],b=after.cells[key];if(same(a,b))continue;
   const unsupported=(cell:DeepReadonly<Cell>|undefined)=>{const {style,numberFormat,...rest}=cellRest(cell);return rest;};
   need(same(unsupported(a),unsupported(b)),'Rich text or named style changed; save an editable copy instead');
   const value=b?.value??{kind:'blank' as const},valueChanged=!same(a?.value??{kind:'blank'},value);
   const styleChanged=!same(normalizeOverlayCellStyle(base,a),normalizeOverlayCellStyle(base,b));
   if(!valueChanged&&!styleChanged)continue;
   const [mr,mc]=key.split(':').map(Number) as [number,number];need(!sheet.merges.some(m=>mr>=m.row&&mr<m.row+m.rowCount&&mc>=m.column&&mc<m.column+m.columnCount&&(mr!==m.row||mc!==m.column)),'Merged subordinate cell must remain locked');
   let cell=native.cells.get(key);const existing=!!cell;
   if(!cell){
    // A new scalar in an unoccupied location can use the existing
    // row/column default style; the final projected-model check decides
    // whether the inherited source formatting is faithfully represented.
    const [r,c]=key.split(':').map(Number) as [number,number];assertCellAddress(r,c);need(value.kind!=='blank'||styleChanged,'Invalid new blank source cell');
    const ws=native.doc.documentElement!,data=one(ws,S,'sheetData',true)!;let row=select(data,S,'row').find(x=>Number(attr(x,'r'))===r);
    if(!row){row=native.doc.createElementNS(S,'row');row.setAttribute('r',String(r));const later=select(data,S,'row').find(x=>Number(attr(x,'r'))>r);data.insertBefore(row,later??null);}
    const el=native.doc.createElementNS(S,'c');el.setAttribute('r',columnName(c)+r);
    const later=select(row,S,'c').find(x=>address(attr(x,'r')).c>c);row.insertBefore(el,later??null);row.removeAttribute('spans');native.cells.set(key,el);cell=el;
    const dim=one(ws,S,'dimension');if(dim){
     // Adding a value may expand the used range, never shrink an
     // original dimension that also accounts for formatting and merges.
     const old=(attr(dim,'ref')??'').split(':');need(old.length<=2,'Invalid source dimension','invalid');
     const start=address(old[0]),end=address(old[1]??old[0]);
     const x=columnName(Math.min(start.c,c))+Math.min(start.r,r),y=columnName(Math.max(end.c,c))+Math.max(end.r,r);
     dim.setAttribute('ref',x===y?x:x+':'+y);
    }
   }
   if(styleChanged)need(Array.from({length:cell.attributes.length},(_,i)=>cell.attributes.item(i)!).every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&['r','s','t'].includes(a.localName??'')),'Cell metadata must remain locked');
   if(valueChanged)setScalar(cell,value,source);
   if(styleChanged||!existing&&related(source.pkg,source.pkg.mainPart!,'styles')){
    styles??=new SheetOverlayStyles(source.pkg,base,options);
    styles.update(cell,existing?a:styles.defaultStyle,b);
   }
   changed=true;
  }
  if(changed)replacements.set(native.path,serializeXml(native.doc,options));
 }
 if(!replacements.size)return Uint8Array.from(bytes);
 const styled=styles?.output();if(styled)replacements.set(styles!.path,styled);
 if(source.shared){
  // Shared-string entries and indices stay intact. Copy-on-write scalar
  // replacement uses an inline string, so repeated references elsewhere
  // are unaffected. Repair only the optional total-reference counter.
  const top=source.shared.doc.documentElement!;if(top.hasAttribute('count')){
   let n=0;for(const sheet of source.sheets)for(const c of sheet.cells.values())if(attr(c,'t')==='s')n++;
   if(attr(top,'count')!==String(n)){top.setAttribute('count',String(n));replacements.set(source.shared.path,serializeXml(source.shared.doc,options));}
  }
 }
 const out=writeOpc(source.pkg,replacements,options),after=openOpc(out,options);
 for(const [name,data]of source.pkg.parts)if(!replacements.has(name))need(bytesEqual(after.parts.get(name)??new Uint8Array(),data),'Unrelated source part changed','invalid');
 return out;
}

type Run=DeepReadonly<TextRun>;
type TextEdit={id:number;text:string};
type Slot={id:number;text:string};
function textRuns(runs:readonly Run[]){return runs.map(r=>r.text).join('');}
function styleRuns(runs:readonly Run[]){return runs.map(({id,text,...style})=>style);}
function uniformRuns(runs:readonly Run[]){const styles=styleRuns(runs);return !!styles.length&&styles.every(r=>same(r,styles[0]));}
/** For a text-only projection with multiple source runs, keep every
 * untouched run. An edit entirely within one source run is reversible;
 * an ambiguous cross-boundary edit must use the full copy editor. */
function textDifference(before:string,after:string):{start:number;end:number;text:string}{
 let start=0;while(start<before.length&&start<after.length&&before[start]===after[start])start++;
 const old=new Set(graphemeBoundaries(before)),next=new Set(graphemeBoundaries(after));
 while(start>0&&(!old.has(start)||!next.has(start)))start--;
 let end=before.length,newEnd=after.length;
 while(end>start&&newEnd>start&&before[end-1]===after[newEnd-1]){end--;newEnd--;}
 while(end<before.length&&newEnd<after.length&&(!old.has(end)||!next.has(newEnd))){end++;newEnd++;}
 return {start,end,text:after.slice(start,newEnd)};
}
function patchOneSlot(before:string,after:string,slots:readonly Slot[],edits:TextEdit[]):void{
 if(before===after)return;
 need(slots.length>0&&slots.map(s=>s.text).join('')===before,'Source text alignment is ambiguous');
 need(!/[\r\n\u2028]/.test(after),'Paragraph boundary changed; save an editable copy instead');
 const change=textDifference(before,after);
 let offset=0;const matches:{slot:Slot;offset:number}[]=[];
 for(const slot of slots){const end=offset+slot.text.length;if(change.start>=offset&&change.end<=end)matches.push({slot,offset});offset=end;}
 // Insert at a shared boundary inherits the left run. Source model
 // re-projection below rejects the result if its visible style differs.
 const match=matches[0];need(match,'Text edit crosses source run boundaries; save an editable copy instead');
 const {slot}=match,start=change.start-match.offset,end=change.end-match.offset;
 edits.push({id:slot.id,text:slot.text.slice(0,start)+change.text+slot.text.slice(end)});
}
function patchRuns(before:readonly Run[],after:readonly Run[],slots:readonly Slot[],edits:TextEdit[]){
 if(same(normalizedRuns(before),normalizedRuns(after)))return;
 const a=before.filter(r=>r.text.length),b=after.filter(r=>r.text.length);
 need(slots.length>0&&slots.map(s=>s.text).join('')===textRuns(before),'Source text alignment is ambiguous');
 if(slots.length===1&&uniformRuns(a)&&(!b.length||uniformRuns(b)&&same(styleRuns(a)[0],styleRuns(b)[0]))){
  const text=textRuns(after);need(!/[\r\n\u2028]/.test(text),'New paragraph or soft break requires an editable copy');if(text!==slots[0]!.text)edits.push({id:slots[0]!.id,text});return;
 }
 if(before.length===after.length&&before.length===slots.length&&same(styleRuns(before),styleRuns(after))&&before.every((r,i)=>r.text===slots[i]!.text)){
  for(const [i,r]of after.entries())if(r.text!==before[i]!.text){need(!/[\r\n\u2028]/.test(r.text),'New paragraph or soft break requires an editable copy');edits.push({id:slots[i]!.id,text:r.text});}return;
 }
 patchOneSlot(textRuns(before),textRuns(after),slots,edits);
}
interface TextShapeTarget{kind:'text';paragraphs:Slot[][]}
interface TableShapeTarget{kind:'table';cells:Map<string,Slot[][]>}
type ShapeTarget=TextShapeTarget|TableShapeTarget;
function directParagraphSlots(body:Element,fields:readonly {id:number;label:string;text:string}[],label:string):Slot[][]|undefined{
 const ps=select(body,A,'p'),out:Slot[][]=[];
 for(const [i,p]of ps.entries()){
  if(childElements(p).some(e=>!['pPr','r','endParaRPr'].some(k=>is(e,A,k))))return;
  const runs=select(p,A,'r'),matched:Slot[]=[];
  for(const [j,r]of runs.entries()){
   const t=one(r,A,'t');if(!t)return;
   const f=fields.find(f=>f.label===label+' · '+(i+1)+'.'+(j+1));
   if(!f||f.text!==scalar(t))return;
   matched.push({id:f.id,text:f.text});
  }
  out.push(matched);
 }
 return out;
}
function slidesPlan(bytes:Uint8Array,base:SlidesDocument,options:ContainerOptions){
 const view=openCompatibleOfficeValues(bytes,'pptx',options),pkg=openOpc(bytes,options),main=pkg.mainPart!,presentation=root(pkg,main,P,'presentation',options).documentElement!,refs=select(one(presentation,P,'sldIdLst',true),P,'sldId');
 need(refs.length===base.slides.length&&view.pages.length===base.slides.length,'Hidden or ambiguous slide sequence');
 const targets:Map<number,ShapeTarget>[]=[];
 for(const [i,ref]of refs.entries()){
  const path=relation(pkg,main,ref.getAttributeNS(R,'id')??undefined,'slide'),slide=root(pkg,path,P,'sld',options).documentElement!,tree=one(one(slide,P,'cSld',true),P,'spTree',true)!;
  const fields=view.pages[i]!.fields,map=new Map<number,ShapeTarget>(),raw=childElements(tree).map((e,j)=>({e,j})).filter(({e})=>!is(e,P,'nvGrpSpPr')&&!is(e,P,'grpSpPr'));
  need(raw.length===base.slides[i]!.shapes.length,'Ambiguous source shape mapping');
  for(const [j,{e,j:sourceIndex}]of raw.entries()){
   const projected=base.slides[i]!.shapes[j]!;
   if(projected.type==='text'){
    need(is(e,P,'sp'),'Ambiguous source text shape');
    const body=one(e,P,'txBody'),paragraphs=body&&directParagraphSlots(body,fields,'Shape '+(sourceIndex+1));
    if(paragraphs&&paragraphs.some(p=>p.length)&&paragraphs.map(p=>p.map(s=>s.text).join('')).join('\n')===textRuns(projected.runs))map.set(j,{kind:'text',paragraphs});
   }else if(projected.type==='table'){
    need(is(e,P,'graphicFrame'),'Ambiguous source table');
    const tbl=one(one(one(e,A,'graphic'),A,'graphicData'),A,'tbl');if(!tbl)continue;
    const cells=new Map<string,Slot[][]>(),rows=select(tbl,A,'tr');
    if(rows.length!==projected.table.cells.length)continue;
    for(const [r,row]of rows.entries()){
     const native=select(row,A,'tc');if(native.length!==projected.table.cells[r]!.length)continue;
     for(const [c,cell]of native.entries()){
      if(['1','true'].includes(attr(cell,'hMerge')??'')||['1','true'].includes(attr(cell,'vMerge')??''))continue;
      const body=one(cell,A,'txBody'),paragraphs=body&&directParagraphSlots(body,fields,'Table '+(sourceIndex+1)+' R'+(r+1)+'C'+(c+1));
      if(paragraphs&&paragraphs.some(p=>p.length)&&paragraphs.map(p=>p.map(s=>s.text).join('')).join('\n')===projected.table.cells[r]![c])cells.set(r+':'+c,paragraphs);
     }
    }
    if(cells.size)map.set(j,{kind:'table',cells});
   }else need(projected.type==='image'?is(e,P,'pic'):projected.type==='group'?is(e,P,'grpSp'):is(e,P,'sp')||is(e,P,'cxnSp'),'Ambiguous source shape identity');
  }
  targets.push(map);
 }
 need(targets.some(m=>m.size>0),'No unambiguous direct slide text');
 return {view,targets};
}
function slidesSave(bytes:Uint8Array,base:SlidesDocument,next:SlidesDocument,options:ContainerOptions):Uint8Array{
 const {view,targets}=slidesPlan(bytes,base,options),edits:TextEdit[]=[];
 need(same({...base,slides:[]},{...next,slides:[]})&&base.slides.length===next.slides.length,'Slide structure changed; save an editable copy instead');
 for(const [i,s]of base.slides.entries()){
  const n=next.slides[i]!;need(same({...s,shapes:[]},{...n,shapes:[]})&&s.shapes.length===n.shapes.length,'Slide structure changed; save an editable copy instead');
  for(const [j,shape]of s.shapes.entries()){
   const current=n.shapes[j]!;if(same(shape,current))continue;
   const target=targets[i]!.get(j);
   if(shape.type==='text'&&current.type==='text'){
    const {runs:a,...restA}=shape,{runs:b,...restB}=current;need(same(restA,restB),'Shape formatting or geometry changed; save an editable copy instead');
    need(target?.kind==='text','Source text shape is not safely mapped');
    const x=splitSlideParagraphs(a),y=splitSlideParagraphs(b);
    need(x.length===y.length&&x.length===target.paragraphs.length,'Paragraph count changed; save an editable copy instead');
    for(const [k,p]of x.entries())patchRuns(p,y[k]!,target.paragraphs[k]!,edits);
   }else if(shape.type==='table'&&current.type==='table'){
    const {table:a,...ra}=shape,{table:b,...rb}=current;
    need(same(ra,rb)&&same({...a,cells:[]},{...b,cells:[]})&&a.cells.length===b.cells.length,'Table layout or formatting changed; save an editable copy instead');
    need(target?.kind==='table','Source table is not safely mapped');
    for(const [r,row]of a.cells.entries()){
     need(row.length===b.cells[r]!.length,'Table columns changed');
     for(const [c,v]of row.entries()){
      const next=b.cells[r]![c]!;if(v===next)continue;
      const slots=target.cells.get(r+':'+c),x=v.split('\n'),y=next.split('\n');
      need(slots&&x.length===y.length&&x.length===slots.length,'Table paragraph structure changed; save an editable copy instead');
      for(const [k,p]of x.entries())patchOneSlot(p,y[k]!,slots[k]!,edits);
     }
    }
   }else fail('Shape structure changed; save an editable copy instead');
  }
 }
 return saveCompatibleOfficeValues(bytes,'pptx',base.documentId,{documentId:base.documentId,sourceSha256:view.sourceSha256,edits},options);
}
function writerPlan(bytes:Uint8Array,base:WriterDocument,options:ContainerOptions){
 const view=openWriterDocxCompatibility(bytes,options),targets=new Map<string,{id:number;text:string}[]>();
 need(base.sections.length===1&&base.sections[0]!.blocks.length===view.blocks.length,'Ambiguous source Word structure');
 const map=(p:DeepReadonly<Paragraph>,source:CompatParagraph)=>{
  if(!p.runs.every(r=>r.type==='text')||!source.items.every(item=>item.kind==='text'))return;
  const slots=source.items.flatMap(item=>item.kind==='text'?[{id:item.segment.id,text:item.segment.text}]:[]);
  if(slots.length&&slots.map(s=>s.text).join('')===p.runs.map(r=>r.type==='text'?r.text:'').join(''))targets.set(p.id,slots);
 };
 for(const [i,b]of base.sections[0]!.blocks.entries()){
  const source=view.blocks[i]!;
  if(b.type==='paragraph'&&source.kind==='paragraph')map(b,source);
  else if(b.type==='table'&&source.kind==='table'){
   if(b.rows.length!==source.rows.length)continue;
   for(const [r,row]of b.rows.entries()){
    if(row.cells.length!==source.rows[r]!.length)continue;
    for(const [c,cell]of row.cells.entries()){
     const ps=source.rows[r]![c]!;if(cell.blocks.length!==ps.length)continue;
     for(const [j,p]of cell.blocks.entries())if(p.type==='paragraph')map(p,ps[j]!);
    }
   }
  }
 }
 need(targets.size>0,'No unambiguous direct Word text');return {view,targets};
}
function writerSave(bytes:Uint8Array,base:WriterDocument,next:WriterDocument,options:ContainerOptions):Uint8Array{
 const {view,targets}=writerPlan(bytes,base,options),edits:TextEdit[]=[];
 need(same({...base,sections:[]},{...next,sections:[]})&&next.sections.length===1,'Word structure changed; save an editable copy instead');
 const a=base.sections[0]!,b=next.sections[0]!;need(same({...a,blocks:[]},{...b,blocks:[]})&&a.blocks.length===b.blocks.length,'Page structure changed; save an editable copy instead');
 function paragraph(p:DeepReadonly<Paragraph>,n:DeepReadonly<Paragraph>){
  if(same(p,n))return;
  const {runs:x,...pa}=p,{runs:y,...pb}=n;
  need(same(pa,pb)&&x.every(r=>r.type==='text')&&y.every(r=>r.type==='text'),'Paragraph layout or object changed; save an editable copy instead');
  patchRuns(x as readonly Run[],y as readonly Run[],targets.get(p.id)??[],edits);
 }
 for(const [i,block]of a.blocks.entries()){
  const nextBlock=b.blocks[i]!;if(same(block,nextBlock))continue;
  if(block.type==='paragraph'&&nextBlock.type==='paragraph')paragraph(block,nextBlock);
  else if(block.type==='table'&&nextBlock.type==='table'){
   need(same({...block,rows:[]},{...nextBlock,rows:[]})&&block.rows.length===nextBlock.rows.length,'Table structure changed');
   for(const [r,row]of block.rows.entries()){
    const nr=nextBlock.rows[r]!;need(same({...row,cells:[]},{...nr,cells:[]})&&row.cells.length===nr.cells.length,'Table rows changed');
    for(const [c,cell]of row.cells.entries()){
     const nc=nr.cells[c]!;need(same({...cell,blocks:[]},{...nc,blocks:[]})&&cell.blocks.length===nc.blocks.length,'Table cell structure changed');
     for(const [j,p]of cell.blocks.entries()){const n=nc.blocks[j]!;if(p.type==='paragraph'&&n.type==='paragraph')paragraph(p,n);else need(same(p,n),'Nested table or block changed');}
    }
   }
  }else fail('Word structure changed; save an editable copy instead');
 }
 return saveWriterDocxCompatibility(bytes,base.documentId,{documentId:base.documentId,sourceSha256:view.sourceSha256,edits},options);
}
function normalizedRuns(runs:readonly Run[]){
 const out:{text:string;style:unknown}[]=[];
 for(const {id,text,...style}of runs){if(!text)continue;const last=out.at(-1);if(last&&same(last.style,style))last.text+=text;else out.push({text,style});}
 return out;
}
function comparable(model:OfficeDocument):unknown{
 if(model.kind==='sheets')return gridComparable(model);
 if(model.kind==='slides')return {...model,slides:model.slides.map(s=>({...s,shapes:s.shapes.map(shape=>shape.type==='text'?{...shape,runs:normalizedRuns(shape.runs)}:shape)}))};
 const block=(p:WriterDocument['sections'][number]['blocks'][number]):unknown=>p.type==='paragraph'?(p.runs.every(r=>r.type==='text')?{...p,runs:normalizedRuns(p.runs as TextRun[])}:p):p.type==='table'?{...p,rows:p.rows.map(r=>({...r,cells:r.cells.map(c=>({...c,blocks:c.blocks.map(block)}))}))}:p;
 return {...model,sections:model.sections.map(s=>({...s,blocks:s.blocks.map(block)}))};
}
/** Independent eligibility: normal editing remains available through the
 * recovered copy even if this narrower, lossless source-write path fails. */
export function supportsSourceOverlay(bytes:Uint8Array,document:OfficeDocument,options:ContainerOptions={}):boolean{
 try{
  if(document.kind==='sheets')gridSource(bytes,options);
  else if(document.kind==='slides')slidesPlan(bytes,document,options);
  else writerPlan(bytes,document,options);
  return true;
 }catch(e){if(e instanceof OfficeError&&['unsupported','invalid','unsafe','limit','conflict'].includes(e.code))return false;throw e;}
}
export function saveSourceOverlay(bytes:Uint8Array,documentId:string,candidate:unknown,options:ContainerOptions={}):Uint8Array{
 const model=validateDocument(candidate);need(model.documentId===documentId,'Document identity mismatch','invalid');need(bytes.byteLength<=MAX,'Source budget','limit');
 const before=recoverEditableOffice(bytes,documentId,model.title,options).document;
 need(before.kind===model.kind,'Document kind mismatch','invalid');
 const out=model.kind==='sheets'&&before.kind==='sheets'?gridSave(bytes,before,model,options):model.kind==='slides'&&before.kind==='slides'?slidesSave(bytes,before,model,options):model.kind==='writer'&&before.kind==='writer'?writerSave(bytes,before,model,options):fail('Unknown source type');
 need(out.byteLength<=MAX,'Output budget','limit');
 // This final semantic check is essential: even if XML edits were
 // possible, never silently accept a model that the source cannot express.
 const reopened=recoverEditableOffice(out,documentId,model.title,options).document;
 need(same(comparable(reopened),comparable(model)),'Source cannot represent all changes; save an editable copy instead');
 return out;
}
