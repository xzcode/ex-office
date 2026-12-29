// SPDX-License-Identifier: MIT
/** Source-backed edits for recovered ordinary Office documents.
 * The renderer supplies only a validated editor model. The verifier
 * reconstructs its own projection and source addresses from authorized bytes.
 * No unrecognized XML is exposed as an executable model or regenerated.
 */
import type {Document,Element} from '@xmldom/xmldom';
import {OfficeError,assertCellAddress,assertUnicode,graphemeBoundaries} from '@office-ex/contracts';
import {validateDocument,splitSlideParagraphs,type OfficeDocument,type SheetsDocument,type Cell,type CellValue,type SlidesDocument,type WriterDocument,type Paragraph,type TextRun,type Shape,type DeepReadonly} from '@office-ex/core';
import {columnName,columnNumber,parseFormula,formulaIsSupported,WorkbookCalculator,type CalculatedValue} from '@office-ex/sheets';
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
interface GridSource{pkg:OpcPackage;ordinaryCalculation:boolean;shared?:{path:string;doc:Document;entries:Element[]};sheets:{path:string;doc:Document;cells:Map<string,Element>}[]}
function gridSource(bytes:Uint8Array,options:ContainerOptions):GridSource{
 const pkg=openOpc(bytes,options);need(pkg.kind==='xlsx'&&pkg.mainPart&&pkg.conformance==='transitional'&&!pkg.hasMacros&&!pkg.hasSignatures&&!pkg.externalRelationships,'Unsafe source workbook','unsafe');
 // Analyze the actual graph, not formatting vocabulary. Cell-only writes
 // never follow printer settings. Supported ordinary formulas use the
 // workbook calculator. Other dependent graphs remain copy-only.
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
 const calc=one(workbook,S,'calcPr'),ordinaryCalculation=(attr(calc,'calcMode')??'auto')==='auto'&&['0','false',undefined].includes(attr(calc,'iterate'))&&['1','true',undefined].includes(attr(calc,'fullPrecision'))&&(attr(calc,'refMode')??'A1')==='A1';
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
  const stack=[ws];while(stack.length){const e=stack.pop()!;need(e.namespaceURI===S,'Foreign worksheet extension requires editable copy');need(!['dataValidation','autoFilter','sortState','tablePart','pivotTable','extLst','sheetProtection','protectedRanges'].includes(e.localName??''),'Dependent worksheet content');stack.push(...childElements(e));}
  const cells=new Map<string,Element>(),rows=new Set<number>();let lastRow=0;
  for(const row of childElements(data)){
   checkCancelled(options);need(is(row,S,'row'),'Invalid row node','invalid');const rn=Number(attr(row,'r'));need(Number.isSafeInteger(rn)&&rn>=1&&rn<=1048576&&!rows.has(rn),'Invalid or duplicate row','invalid');rows.add(rn);need(rn>lastRow,'Unordered source rows');lastRow=rn;let lastColumn=0;
   for(const c of childElements(row)){
    need(is(c,S,'c')&&++count<=100000,'Invalid cell or cell budget');const pos=address(attr(c,'r'));need(pos.r===rn&&!cells.has(pos.key),'Duplicate or misplaced cell','invalid');need(pos.c>lastColumn,'Unordered source cells');lastColumn=pos.c;
    const f=one(c,S,'f');
    if(f){
     need(ordinaryCalculation,'Manual, iterative or nonstandard calculation mode');
     // Direct A1 formulas only: never reinterpret shared, array, spill,
     // data-table, names, opaque attributes, or external expressions.
     need(f.attributes.length===0&&childElements(c).every(e=>is(e,S,'f')||is(e,S,'v'))&&['n','str','b','e'].includes(attr(c,'t')??'n'),'Unsupported source formula profile');
     need(formulaIsSupported(parseFormula('='+scalar(f))),'Unsupported source formula');
     need(Array.from({length:c.attributes.length},(_,i)=>c.attributes.item(i)!).every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&['r','s','t'].includes(a.localName??'')),'Formula metadata must remain locked');
    }
    if(attr(c,'t')==='s'){const v=one(c,S,'v',true)!,n=Number(scalar(v));need(shared&&Number.isSafeInteger(n)&&n>=0&&n<shared.entries.length,'Invalid shared string reference','invalid');}
    cells.set(pos.key,c);
   }
  }
  sheets.push({path,doc,cells});
 }
 need(sheets.length===(pkg.relationships.get(main)??[]).filter(r=>r.type===R+'/worksheet').length,'Unreferenced worksheet');
 return {pkg,ordinaryCalculation,shared,sheets};
}
function cellRest(cell:DeepReadonly<Cell>|undefined){if(!cell)return {};const {value,...rest}=cell;return rest;}
function scalarValue(value:DeepReadonly<CellValue>):asserts value is DeepReadonly<Exclude<CellValue,{kind:'formula'}>>{
 need(['blank','string','number','boolean','error'].includes(value.kind),'Only ordinary scalar values are source-editable');
 if(value.kind==='string'){need(!value.phonetic,'Phonetic annotations require native semantic editing');assertUnicode(value.value);need(value.value.length<=32767&&!/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/u.test(value.value),'Invalid string value','invalid');}
 if(value.kind==='number')need(Number.isFinite(value.value),'Nonfinite value','invalid');
}
/** Verify that every source formula is present in the projection, and
 * every calculation input has a represented ordinary scalar data type.
 * A cached formula silently recovered as a constant is never eligible. */
function decodeScalarText(s:string):string{return s.replace(/_x([a-f\d]{4})_/gi,(_,hex:string)=>String.fromCharCode(parseInt(hex,16)));}
function sourceScalar(source:GridSource,c:Element):CalculatedValue{
 const t=attr(c,'t')??'n',v=one(c,S,'v'),raw=v?scalar(v):undefined;
 const stringValue=(e:Element)=>{
  const direct=one(e,S,'t'),runs=select(e,S,'r');need(!select(e,S,'rPh').length,'Annotated calculation input requires native semantic editing');need(!(direct&&runs.length),'Ambiguous calculation input string');
  return decodeScalarText(direct?scalar(direct):runs.map(r=>scalar(one(r,S,'t',true)!)).join(''));
 };
 if(t==='s'){need(raw!==undefined&&source.shared,'Invalid shared calculation input');const n=Number(raw);need(Number.isSafeInteger(n)&&source.shared.entries[n],'Invalid shared calculation input');return {kind:'string',value:stringValue(source.shared.entries[n]!)};}
 if(t==='inlineStr')return {kind:'string',value:stringValue(one(c,S,'is',true)!)};
 if(t==='n'){if(raw===undefined||raw==='')return {kind:'blank'};const n=Number(raw);need(Number.isFinite(n),'Unrepresented numeric input');return {kind:'number',value:n};}
 if(t==='b'){need(raw==='0'||raw==='1','Unrepresented boolean input');return {kind:'boolean',value:raw==='1'};}
 if(t==='str')return raw===undefined?{kind:'blank'}:{kind:'string',value:decodeScalarText(raw)};
 if(t==='e'){need(raw&&['#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A','#SPILL!','#CALC!'].includes(raw),'Unrepresented error input');return {kind:'error',value:raw as Extract<CalculatedValue,{kind:'error'}>['value']};}
 return fail('Unrepresented calculation input type');
}
function verifyCalculationProjection(source:GridSource,model:DeepReadonly<SheetsDocument>,force=false):void{
 let hasFormula=false;
 for(const [i,sheet]of source.sheets.entries())for(const [key,c]of sheet.cells){
  const f=one(c,S,'f');if(!f)continue;hasFormula=true;
  const value=model.sheets[i]?.cells[key]?.value;
  need(value?.kind==='formula'&&value.source==='='+scalar(f),'Formula not represented in the source projection');
 }
 if(!hasFormula&&!force)return;
 need(source.ordinaryCalculation,'Unsupported source calculation mode');
 for(const [i,sheet]of source.sheets.entries())for(const [key,c]of sheet.cells){
  if(one(c,S,'f'))continue;
  need(same(sourceScalar(source,c),model.sheets[i]?.cells[key]?.value??{kind:'blank'}),'Calculation input not faithfully represented');
 }
}
function calculationResult(model:DeepReadonly<SheetsDocument>,options:ContainerOptions){
 const calculation=new WorkbookCalculator().calculate(model,{maxSteps:5_000_000,cancellation:{get cancelled(){return !!options.signal?.aborted;},throwIfCancelled(){checkCancelled(options);}}});
 for(const sheet of model.sheets)for(const [key,c]of Object.entries(sheet.cells))if(c.value.kind==='formula'){
  checkCancelled(options);need(formulaIsSupported(parseFormula(c.value.source)),'Unsupported formula');
  const [row,column]=key.split(':').map(Number) as [number,number],result=calculation.get(sheet.id,row,column);
  need((result.state==='valid'||result.state==='error')&&result.value&&result.reason!=='cycle','Formula result is not safely calculable');
 }
 return calculation;
}
function formulaCache(cell:Element,value:CalculatedValue):boolean{
 const doc=cell.ownerDocument!,old=one(cell,S,'v'),type=value.kind==='string'?'str':value.kind==='boolean'?'b':value.kind==='error'?'e':'n';
 const content=value.kind==='blank'?'':value.kind==='boolean'?(value.value?'1':'0'):value.kind==='string'?encode(value.value):String(value.value);
 scalarValue(value);
 if((attr(cell,'t')??'n')===type&&old&&scalar(old)===content)return false;
 if(type==='n')cell.removeAttribute('t');else cell.setAttribute('t',type);
 const v=old??doc.createElementNS(S,'v');v.textContent=content;if(!old)cell.appendChild(v);
 return true;
}
function setFormula(cell:Element,value:DeepReadonly<Extract<CellValue,{kind:'formula'}>>,source:GridSource):void{
 need(source.ordinaryCalculation,'Unsupported source calculation mode');
 need(formulaIsSupported(parseFormula(value.source)),'Unsupported formula');
 // Reuse the scalar writer to validate the old slot and safely detach
 // any shared string reference; formulas only have direct f/v children.
 setScalar(cell,{kind:'blank'},source);
 const f=cell.ownerDocument!.createElementNS(S,'f');f.textContent=value.source.slice(1);cell.appendChild(f);
}
function setScalar(cell:Element,value:DeepReadonly<CellValue>,source:GridSource):void{
 scalarValue(value);const doc=cell.ownerDocument!,oldType=attr(cell,'t')??'n';
 need(Array.from({length:cell.attributes.length},(_,i)=>cell.attributes.item(i)!).every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&['r','s','t'].includes(a.localName??'')),'Cell metadata must remain locked');
 need(childElements(cell).every(e=>is(e,S,'v')||is(e,S,'is')||is(e,S,'f')&&e.attributes.length===0),'Cell contains non-scalar markup');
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
 const source=gridSource(bytes,options);verifyCalculationProjection(source,base);
 need(same({...base,sheets:base.sheets.map(({cells,...s})=>s)},{...next,sheets:next.sheets.map(({cells,...s})=>s)}),'Formatting or workbook structure changed; save an editable copy instead');
 const replacements=new Map<string,Uint8Array>();let styles:SheetOverlayStyles|undefined;
 const hasFormula=next.sheets.some(s=>Object.values(s.cells).some(c=>c.value.kind==='formula'));
 // Formula-bearing sources require ordinary scalar inputs even when a
 // formula is introduced into a previously constant-only workbook.
 if(hasFormula)verifyCalculationProjection(source,base,true);
 let valuesChanged=false;const modified=new Set<string>();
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
   if(valueChanged){valuesChanged=true;if(value.kind==='formula')setFormula(cell,value,source);else setScalar(cell,value,source);}
   if(styleChanged||!existing&&related(source.pkg,source.pkg.mainPart!,'styles')){
    styles??=new SheetOverlayStyles(source.pkg,base,options);
    styles.update(cell,existing?a:styles.defaultStyle,b);
   }
   changed=true;
  }
  if(changed)modified.add(native.path);
 }
 if(!modified.size)return Uint8Array.from(bytes);
 // Never keep stale formula caches after changing a dependency. Recompute
 // every ordinary formula across every sheet; only affected XML parts
 // change. Style-only edits keep the original cache bytes.
 if(valuesChanged&&hasFormula){
  // A previously saved result that disagrees with this engine can be a
  // stale cache or a semantic difference. Do not overwrite such results
  // without an explicit reconstructed-copy choice.
  const original=calculationResult(base,options);
  const pristine=gridSource(bytes,options);
  for(const [i,sheet]of pristine.sheets.entries())for(const [key,cell]of sheet.cells){
   if(!one(cell,S,'f'))continue;
   const cached=one(cell,S,'v');if(!cached||scalar(cached)===''&&(attr(cell,'t')??'n')!=='str')continue;
   const [r,c]=key.split(':').map(Number) as [number,number],expected=original.get(base.sheets[i]!.id,r,c).value!,actual=sourceScalar(pristine,cell);
   const close=expected.kind==='number'&&actual.kind==='number'&&Math.abs(expected.value-actual.value)<=Math.max(Math.abs(expected.value),Math.abs(actual.value),1)*1e-12;
   need(close||same(expected,actual),'Original formula cache differs from the supported calculation engine');
  }
  const calculation=calculationResult(next,options);
  for(const [i,sheet]of next.sheets.entries())for(const [key,c]of Object.entries(sheet.cells))if(c.value.kind==='formula'){
   const native=source.sheets[i]!,cell=native.cells.get(key);need(cell&&one(cell,S,'f'),'Missing projected formula slot');
   const [r,col]=key.split(':').map(Number) as [number,number];
   if(formulaCache(cell,calculation.get(sheet.id,r,col).value!))modified.add(native.path);
  }
 }
 for(const sheet of source.sheets)if(modified.has(sheet.path))replacements.set(sheet.path,serializeXml(sheet.doc,options));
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
 * untouched run. Replacements may span source slots, while their native
 * run properties remain intact. The final projection rejects ambiguity. */
function textDifference(before:string,after:string):{start:number;end:number;text:string}{
 let start=0;while(start<before.length&&start<after.length&&before[start]===after[start])start++;
 const old=new Set(graphemeBoundaries(before)),next=new Set(graphemeBoundaries(after));
 while(start>0&&(!old.has(start)||!next.has(start)))start--;
 let end=before.length,newEnd=after.length;
 while(end>start&&newEnd>start&&before[end-1]===after[newEnd-1]){end--;newEnd--;}
 while(end<before.length&&newEnd<after.length&&(!old.has(end)||!next.has(newEnd))){end++;newEnd++;}
 return {start,end,text:after.slice(start,newEnd)};
}
function patchOneSlot(before:string,after:string,slots:readonly Slot[],edits:TextEdit[],inheritRight=false):void{
 if(before===after)return;
 need(slots.length>0&&slots.map(s=>s.text).join('')===before,'Source text alignment is ambiguous');
 need(!/[\r\n\u2028]/.test(after),'Paragraph boundary changed; save an editable copy instead');
 const change=textDifference(before,after),positions:{slot:Slot;start:number;end:number}[]=[];
 let offset=0;for(const slot of slots){positions.push({slot,start:offset,end:offset+slot.text.length});offset+=slot.text.length;}
 const left=positions.filter(p=>p.start<=change.start&&change.start<=p.end&&p.slot.text.length);
 const right=positions.find(p=>p.start<=change.start&&change.start<p.end);
 const receiver=(inheritRight?right??left.at(-1):left[0])??positions[0];
 need(receiver,'Missing source text slot');
 for(const p of positions){
  const intersects=p.start<change.end&&p.end>change.start&&p.slot.text.length>0;
  if(!intersects&&p!==receiver)continue;
  const a=Math.max(0,Math.min(p.slot.text.length,change.start-p.start)),b=Math.max(a,Math.min(p.slot.text.length,change.end-p.start));
  const text=p.slot.text.slice(0,a)+(p===receiver?change.text:'')+p.slot.text.slice(b);
  if(text!==p.slot.text)edits.push({id:p.slot.id,text});
 }
}
function patchRuns(before:readonly Run[],after:readonly Run[],slots:readonly Slot[],edits:TextEdit[],inheritRight=false){
 if(same(normalizedRuns(before),normalizedRuns(after)))return;
 const a=before.filter(r=>r.text.length),b=after.filter(r=>r.text.length);
 need(slots.length>0&&slots.map(s=>s.text).join('')===textRuns(before),'Source text alignment is ambiguous');
 if(slots.length===1&&uniformRuns(a)&&(!b.length||uniformRuns(b)&&same(styleRuns(a)[0],styleRuns(b)[0]))){
  const text=textRuns(after);need(!/[\r\n\u2028]/.test(text),'New paragraph or soft break requires an editable copy');if(text!==slots[0]!.text)edits.push({id:slots[0]!.id,text});return;
 }
 if(before.length===after.length&&before.length===slots.length&&same(styleRuns(before),styleRuns(after))&&before.every((r,i)=>r.text===slots[i]!.text)){
  for(const [i,r]of after.entries())if(r.text!==before[i]!.text){need(!/[\r\n\u2028]/.test(r.text),'New paragraph or soft break requires an editable copy');edits.push({id:slots[i]!.id,text:r.text});}return;
 }
 patchOneSlot(textRuns(before),textRuns(after),slots,edits,inheritRight);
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
    for(const [k,p]of x.entries())patchRuns(p,y[k]!,target.paragraphs[k]!,edits,true);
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
  if(document.kind==='sheets'){const source=gridSource(bytes,options);verifyCalculationProjection(source,document);if(document.sheets.some(s=>Object.values(s.cells).some(c=>c.value.kind==='formula')))calculationResult(document,options);}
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
