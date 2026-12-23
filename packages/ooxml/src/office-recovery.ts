// SPDX-License-Identifier: MIT
/** Loss-aware editable import. This is a NEW-document projection, not a
 * permission to rewrite the source package. Unknown XML is never executed,
 * evaluated, or copied into a renderer. The source stays untouched. */
import type {Element} from '@xmldom/xmldom';
import {OfficeError,assertUnicode,assertCellAddress} from '@office-ex/contracts';
import {createDocument,validateDocument,makeImageResource,DEFAULT_SLIDE_TABLE_STYLE,type OfficeDocument,type Cell,type CellStyle,type CellValue,type Color,type Geometry,type Inline,type Paragraph,type Shape,type Sheet,type SlideTableData,type TextStyle,type WriterBlock,type WriterDocument,type SheetsDocument,type SlidesDocument,type SheetRichRun,type Table} from '@office-ex/core';
import {columnNumber,parseFormula,formulaIsSupported} from '@office-ex/sheets';
import {openOpc,type OpcPackage} from './opc.js';
import {parseXml,childElements} from './xml.js';
import {checkCancelled,type ContainerOptions} from './limits.js';
import {openWriterDocx,writeWriterDocx} from './writer-docx.js';
import {openSheetsXlsx,writeSheetsXlsx,readRecoverySheetFormatting} from './sheets-xlsx.js';
import {openSlidesPptx,writeSlidesPptx} from './slides-pptx.js';
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main',S='http://schemas.openxmlformats.org/spreadsheetml/2006/main',P='http://schemas.openxmlformats.org/presentationml/2006/main',A='http://schemas.openxmlformats.org/drawingml/2006/main',WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAX=32*1024*1024,MAX_TEXT=3*1024*1024;
export type RecoveryFormat='docx'|'xlsx'|'pptx';
export interface RecoveryLosses {formatting:number;objects:number;formulas:number;visibility:number;structure:number}
export interface EditableOfficeCopy {format:RecoveryFormat;document:OfficeDocument;losses:RecoveryLosses}
function need(value:unknown,message:string,code:'unsupported'|'invalid'|'limit'|'unsafe'='unsupported'):asserts value{if(!value)throw new OfficeError(code,'Editable copy: '+message);}
const is=(e:Element,ns:string,local:string)=>e.namespaceURI===ns&&e.localName===local;
const select=(e:Element|undefined,ns:string,local:string)=>e?childElements(e).filter(c=>is(c,ns,local)):[];
function one(e:Element|undefined,ns:string,local:string,required=false):Element|undefined{const list=select(e,ns,local);need(list.length<=1&&(!required||list.length===1),'Invalid '+local+' cardinality','invalid');return list[0];}
const attr=(e:Element|undefined,name:string)=>e?.hasAttribute(name)?e.getAttribute(name)??undefined:undefined;
const wa=(e:Element|undefined,name:string)=>e?.hasAttributeNS(W,name)?e.getAttributeNS(W,name)??undefined:undefined;
const on=(v:string|undefined)=>v==='1'||v==='true'||v==='on';
const off=(v:string|undefined)=>v==='0'||v==='false'||v==='off';
const bounded=(v:string|undefined,min:number,max:number)=>{if(v===undefined||!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(v))return;const n=Number(v);if(Number.isFinite(n)&&n>=min&&n<=max)return n;};
const exact=(v:string|undefined,min:number,max:number)=>{const n=bounded(v,min,max);need(n!==undefined&&Number.isSafeInteger(n),'Invalid integer geometry or index','invalid');return n;};
const rgb=(hex:string|undefined):Color|undefined=>hex&&/^[a-f\d]{6}$/i.test(hex)?{kind:'rgba',red:parseInt(hex.slice(0,2),16),green:parseInt(hex.slice(2,4),16),blue:parseInt(hex.slice(4,6),16),alpha:255}:undefined;
const white=()=>rgb('FFFFFF')!;
const black=()=>rgb('000000')!;
function scalar(e:Element):string{need(!childElements(e).length,'Nested scalar','invalid');return e.textContent??'';}
function clean(s:string,max=32767):string{assertUnicode(s);need(s.length<=max,'Text exceeds editable copy budget','limit');return s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff]/g,'�');}
const decode=(s:string)=>clean(s.replace(/_x([a-f\d]{4})_/gi,(_,hex:string)=>String.fromCharCode(parseInt(hex,16))));
const validFont=(s:string|undefined)=>s&&s.length<=512&&!/[\x00-\x1f\x7f]/.test(s)?s:undefined;
const position=(v:string|undefined):[number,number]=>{const m=/^([A-Z]{1,3})([1-9]\d*)$/.exec(v??'');need(m,'Invalid cell address','invalid');const r=Number(m[2]),c=columnNumber(m[1]!);assertCellAddress(r,c);return [r,c];};
function range(v:string|undefined){const p=(v??'').split(':');need(p.length===1||p.length===2,'Invalid merge range','invalid');const [row,column]=position(p[0]),[r,c]=position(p[1]??p[0]);need(r>=row&&c>=column,'Invalid merge bounds','invalid');return {row,column,rowCount:r-row+1,columnCount:c-column+1};}
function family(style:TextStyle,name:string|undefined){const f=validFont(name);if(f)style.fontFamily=f;}
function alignment(v:string|undefined):TextStyle['alignment']|undefined{return v==='left'||v==='l'||v==='start'?'start':v==='right'||v==='r'||v==='end'?'end':v==='center'||v==='ctr'?'center':v==='both'||v==='just'||v==='justify'?'justify':undefined;}
class Importer {
 readonly losses:RecoveryLosses={formatting:0,objects:0,formulas:0,visibility:0,structure:0};
 private serial=0;private texts=0;private objects=0;private imageBytes=0;
 constructor(readonly pkg:OpcPackage,readonly options:ContainerOptions){}
 id(kind:string){return 'import-'+kind+'-'+(++this.serial);}
 charge(s:string){need((this.texts+=s.length)<=MAX_TEXT,'Text budget','limit');return s;}
 check(){checkCancelled(this.options);need(++this.objects<=200000,'Object budget','limit');}
 root(path:string,ns:string,name:string){const bytes=this.pkg.parts.get(path);need(bytes,'Missing XML part','invalid');const e=parseXml(bytes,this.options).documentElement;need(e&&is(e,ns,name),'Unexpected '+name+' root','invalid');return e;}
 part(owner:string,id:string|undefined,type:string,required=true){const rs=(this.pkg.relationships.get(owner)??[]).filter(r=>r.id===id&&r.type===R+'/'+type);need(rs.length<=1&&(!required||rs.length===1),'Invalid '+type+' relation','invalid');if(!rs.length)return;const r=rs[0]!;need(r.mode==='Internal'&&r.targetPart&&!r.fragment,'Nonlocal '+type+' dependency','unsafe');return r.targetPart;}
 related(owner:string,type:string){const rs=(this.pkg.relationships.get(owner)??[]).filter(r=>r.type===R+'/'+type);need(rs.length<=1,'Ambiguous '+type+' relationship','invalid');return rs.length?this.part(owner,rs[0]!.id,type):undefined;}
 // Only a verified local raster can enter the normal document model.
 image(model:OfficeDocument,owner:string,blip:Element|undefined){
  const id=blip?.getAttributeNS(R,'embed')??undefined;if(!id){this.losses.objects++;return;}
  try{const path=this.part(owner,id,'image')!,bytes=this.pkg.parts.get(path);need(bytes,'Missing image','invalid');const resource=makeImageResource(bytes);
   if(!model.resources[resource.id]){need((this.imageBytes+=bytes.byteLength)<=12*1024*1024,'Image budget','limit');model.resources[resource.id]=resource;}
   return resource;
  }catch(e){if(e instanceof OfficeError&&['unsupported','invalid','unsafe','limit'].includes(e.code)){this.losses.objects++;return;}throw e;}
 }
 protection(e:Element|undefined,ns:string,names:readonly string[]){for(const n of names){const p=one(e,ns,n);need(!p||!p.attributes.length&&!childElements(p).length&&!p.textContent?.trim(),'Explicit document protection','unsafe');}}
}
function sheetString(e:Element,i:Importer,formatting:ReturnType<typeof readRecoverySheetFormatting>):{text:string;richText?:SheetRichRun[]}{
 const direct=one(e,S,'t'),runs=select(e,S,'r');need(!(direct&&runs.length),'Ambiguous string content','invalid');
 if(direct)return {text:decode(scalar(direct))};
 const rs:SheetRichRun[]=[];
 for(const r of runs){const t=one(r,S,'t',true)!,text=decode(scalar(t));if(!text)continue;const pr=one(r,S,'rPr'),style=pr?formatting.richFont(pr):undefined;rs.push({text,...(style&&Object.keys(style).length?{style}:{})});}
 const text=rs.map(r=>r.text).join('');need(text.length<=32767,'String length','limit');
 if(rs.length>256){i.losses.formatting++;return {text};}
 return {text,...(rs.length?{richText:rs}:{})};
}
function recoverSheets(i:Importer,id:string,title:string):SheetsDocument{
 const main=i.pkg.mainPart!,wb=i.root(main,S,'workbook');
 i.protection(wb,S,['workbookProtection']);need(!one(wb,S,'externalReferences')&&!one(wb,S,'pivotCaches'),'External or pivot workbook dependency','unsafe');
 const d=createDocument('sheets',id,title),fmt=readRecoverySheetFormatting(i.pkg,i.options,()=>i.losses.formatting++);d.defaultTextStyle=fmt.font;
 d.dateSystem=on(attr(one(wb,S,'workbookPr'),'date1904'))?'1904':'1900';
 const sharedPath=i.related(main,'sharedStrings'),shared=sharedPath?select(i.root(sharedPath,S,'sst'),S,'si').map(e=>sheetString(e,i,fmt)):[];
 need(shared.length<=100000,'Shared strings budget','limit');
 const formulaNames=select(one(wb,S,'definedNames'),S,'definedName').length>0;
 const defs=select(one(wb,S,'sheets',true),S,'sheet');need(defs.length>0&&defs.length<=128,'Worksheet budget','limit');
 d.sheets=[];let count=0;const used=new Set<string>();
 for(const def of defs){
  i.check();const path=i.part(main,def.getAttributeNS(R,'id')??undefined,'worksheet')!;need(!used.has(path),'Duplicate worksheet','invalid');used.add(path);
  const root=i.root(path,S,'worksheet');i.protection(root,S,['sheetProtection','protectedRanges']);
  if((attr(def,'state')??'visible')!=='visible')i.losses.visibility++;
  const name=attr(def,'name');need(name&&name.length<=31,'Invalid sheet name','invalid');
  const sheet:Sheet={id:'sheet-'+(d.sheets.length+1),name,cells:{},rows:{},columns:{},merges:[]};
  const geo=one(root,S,'sheetFormatPr'),rh=bounded(attr(geo,'defaultRowHeight'),.01,409),cw=bounded(attr(geo,'defaultColWidth')??attr(geo,'baseColWidth'),.01,255);
  if(rh!==undefined||cw!==undefined)sheet.defaultGeometry={rowHeight:Math.round((rh??15)*12700),...(cw!==undefined?{columnWidth:Math.round(cw*9525*7)}:{})};
  if(geo&&attr(geo,'baseColWidth')!=='8')i.losses.formatting++;
  for(const col of select(one(root,S,'cols'),S,'col')){
   const start=exact(attr(col,'min'),1,16384),end=exact(attr(col,'max'),start,16384),width=bounded(attr(col,'width'),.01,255);
   for(let c=start;c<=end;c++){need(!sheet.columns[c],'Overlapping column definitions','invalid');sheet.columns[c]={...(width!==undefined?{width:Math.round(width*9525*7)}:{}),...(attr(col,'hidden')!==undefined?{hidden:on(attr(col,'hidden'))}:{})};}
   if(attr(col,'style')!==undefined)i.losses.formatting++;
  }
  const view=one(one(root,S,'sheetViews'),S,'sheetView');
  if(view){const rightToLeft=on(attr(view,'rightToLeft')),showGridLines=!off(attr(view,'showGridLines')),pane=one(view,S,'pane');sheet.view={rightToLeft,showGridLines};if(pane&&attr(pane,'state')==='frozen'){const r=bounded(attr(pane,'ySplit')??'0',0,1048575),c=bounded(attr(pane,'xSplit')??'0',0,16383);if(Number.isInteger(r)&&Number.isInteger(c)){sheet.view.frozenRows=r;sheet.view.frozenColumns=c;}else i.losses.formatting++;}}
  for(const row of select(one(root,S,'sheetData',true),S,'row')){
   i.check();const rn=exact(attr(row,'r'),1,1048576),ht=bounded(attr(row,'ht'),.01,409);
   if(ht!==undefined||attr(row,'hidden')!==undefined)sheet.rows[rn]={...(ht!==undefined?{height:Math.round(ht*12700)}:{}),...(attr(row,'hidden')!==undefined?{hidden:on(attr(row,'hidden'))}:{})};
   if(attr(row,'s')!==undefined)i.losses.formatting++;
   for(const c of select(row,S,'c')){
    need(++count<=100000,'Cell budget','limit');const [r,col]=position(attr(c,'r'));need(r===rn,'Cell row mismatch','invalid');const key=r+':'+col;need(!Object.hasOwn(sheet.cells,key),'Duplicate cell','invalid');
    const t=attr(c,'t')??'n',f=one(c,S,'f'),v=one(c,S,'v'),inline=one(c,S,'is');need(!(v&&inline),'Ambiguous cell value','invalid');
    const raw=v?scalar(v):undefined;let value:CellValue={kind:'blank'},richText:SheetRichRun[]|undefined;
    if(t==='s'){need(!f&&raw!==undefined,'Invalid shared cell','invalid');const s=shared[exact(raw,0,shared.length-1)]!;value={kind:'string',value:s.text};richText=s.richText;}
    else if(t==='inlineStr'){need(inline&&!f,'Invalid inline cell','invalid');const s=sheetString(inline,i,fmt);value={kind:'string',value:s.text};richText=s.richText;}
    else if(t==='b'&&raw!==undefined){need(raw==='0'||raw==='1','Invalid boolean','invalid');value={kind:'boolean',value:raw==='1'};}
    else if(t==='n'&&raw!==undefined&&raw!==''){const n=bounded(raw,-Number.MAX_VALUE,Number.MAX_VALUE);need(n!==undefined,'Invalid number','invalid');value={kind:'number',value:n};}
    else if(t==='e'&&raw!==undefined&&['#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A','#SPILL!','#CALC!'].includes(raw))value={kind:'error',value:raw as Extract<CellValue,{kind:'error'}>['value']};
    else if(t==='str'||t==='d'||t==='e'){if(raw!==undefined)value={kind:'string',value:decode(raw)};if(t!=='str')i.losses.formatting++;}
    else if(raw!==undefined){value={kind:'string',value:decode(raw)};i.losses.formatting++;}
    // Preserve ordinary supported formulas. Shared/array/named or unknown
    // expressions cannot safely be recalculated from the projection.
    if(f){const formula=clean(scalar(f));let supported=false;
     if(formula&&!formulaNames&&!f.attributes.length)try{supported=formulaIsSupported(parseFormula('='+formula));}catch(e){if(!(e instanceof OfficeError))throw e;}
     if(supported)value={kind:'formula',source:'='+formula};
     else{i.losses.formulas++;if(value.kind==='blank')value={kind:'string',value:formula?'='+formula:'[uncached formula]'};}
    }
    if(value.kind==='string')i.charge(value.value);
    const st=fmt.styles[exact(attr(c,'s')??'0',0,fmt.styles.length-1)]!;sheet.cells[key]={value,...st,...(richText?{richText}:{})};
   }
  }
  for(const m of select(one(root,S,'mergeCells'),S,'mergeCell')){
   const q=range(attr(m,'ref'));if(q.rowCount*q.columnCount<=1)continue;
   if(Object.entries(sheet.cells).some(([k,c])=>{const [r,col]=k.split(':').map(Number) as [number,number];return c.value.kind!=='blank'&&r>=q.row&&r<q.row+q.rowCount&&col>=q.column&&col<q.column+q.columnCount&&(r!==q.row||col!==q.column);})){i.losses.structure++;continue;}
   if(sheet.merges.some(m=>m.row<q.row+q.rowCount&&q.row<m.row+m.rowCount&&m.column<q.column+q.columnCount&&q.column<m.column+m.columnCount)){i.losses.structure++;continue;}
   need(sheet.merges.length<10000,'Merge budget','limit');sheet.merges.push(q);
  }
  for(const child of childElements(root))if(!['dimension','sheetViews','sheetFormatPr','cols','sheetData','mergeCells','pageMargins'].some(n=>is(child,S,n)))i.losses.structure++;
  d.sheets.push(sheet);
 }
 return d;
}
function wordFont(pr:Element|undefined):TextStyle{
 const s:TextStyle={};if(!pr)return s;
 const fs=one(pr,W,'rFonts'),size=bounded(wa(one(pr,W,'sz'),'val'),2,3276);family(s,wa(fs,'ascii')??wa(fs,'hAnsi')??wa(fs,'eastAsia'));if(size!==undefined)s.fontSize=Math.round(size)*6350;
 for(const [tag,key]of [['b','bold'],['i','italic'],['strike','writerStrike']] as const){const p=one(pr,W,tag);if(p)s[key]=!off(wa(p,'val'));}
 const u=one(pr,W,'u');if(u)s.underline=(wa(u,'val')??'single')!=='none'&&!off(wa(u,'val'));
 const color=rgb(wa(one(pr,W,'color'),'val'));if(color)s.color=color;
 const shade=rgb(wa(one(pr,W,'shd'),'fill'));if(shade)s.writerShading=shade;
 return s;
}
function recoverWord(i:Importer,id:string,title:string):WriterDocument{
 const main=i.pkg.mainPart!,root=i.root(main,W,'document'),body=one(root,W,'body',true)!,settings=i.related(main,'settings');
 if(settings){const s=i.root(settings,W,'settings');need(!one(s,W,'documentProtection')&&!one(s,W,'writeProtection'),'Explicit Word protection','unsafe');}
 const d=createDocument('writer',id,title);d.defaultTextStyle={fontFamily:'Arial',fontSize:152400};
 const sec=d.sections[0]!,last=one(body,W,'sectPr'),sz=one(last,W,'pgSz'),mar=one(last,W,'pgMar'),width=bounded(wa(sz,'w'),1440,31680),height=bounded(wa(sz,'h'),1440,31680);
 if(width&&height){const margins={top:Math.round(bounded(wa(mar,'top'),0,31680)??1440)*635,right:Math.round(bounded(wa(mar,'right'),0,31680)??1440)*635,bottom:Math.round(bounded(wa(mar,'bottom'),0,31680)??1440)*635,left:Math.round(bounded(wa(mar,'left'),0,31680)??1440)*635};if(margins.left+margins.right<width*635&&margins.top+margins.bottom<height*635)sec.page={width:Math.round(width)*635,height:Math.round(height)*635,margins};}
 const pageWidth=sec.page.width-sec.page.margins.left-sec.page.margins.right,pageHeight=sec.page.height-sec.page.margins.top-sec.page.margins.bottom;
 const stylesPath=i.related(main,'styles'),styles=new Map<string,TextStyle>();
 if(stylesPath){const root=i.root(stylesPath,W,'styles');const defaults=one(one(one(root,W,'docDefaults'),W,'rPrDefault'),W,'rPr');Object.assign(d.defaultTextStyle,wordFont(defaults));delete d.defaultTextStyle.writerStrike;delete d.defaultTextStyle.writerShading;for(const style of select(root,W,'style')){const key=wa(style,'styleId');if(key)styles.set(key,wordFont(one(style,W,'rPr')));}}
 function paragraph(p:Element,available:number):Paragraph{
  i.check();const pr=one(p,W,'pPr'),ps=styles.get(wa(one(pr,W,'pStyle'),'val')??'')??{},align=alignment(wa(one(pr,W,'jc'),'val')),style:TextStyle={...(align?{alignment:align}:{})};
  const runs:Inline[]=[];
  function push(text:string,s:TextStyle){if(text)runs.push({id:i.id('run'),type:'text',text:i.charge(clean(text,1000000)),...(Object.keys(s).length?{style:s}:{})});}
  function walk(e:Element):void{
   i.check();if(e.namespaceURI!==W){i.losses.structure++;return;}
   if(['p','hyperlink','ins','moveTo','sdt','sdtContent','smartTag','fldSimple','customXml'].includes(e.localName??'')){for(const c of childElements(e))if(!is(c,W,'pPr')&&!is(c,W,'sdtPr'))walk(c);return;}
   if(is(e,W,'r')){
    const rp=one(e,W,'rPr'),rStyle={...ps,...styles.get(wa(one(rp,W,'rStyle'),'val')??''),...wordFont(rp)};
    for(const n of childElements(e)){
     if(is(n,W,'t'))push(scalar(n),rStyle);
     else if(is(n,W,'tab'))runs.push({id:i.id('tab'),type:'tab'});
     else if(is(n,W,'br')||is(n,W,'cr'))runs.push({id:i.id('break'),type:'line-break'});
     else if(is(n,W,'drawing')){
      const drawing=one(n,WP,'inline')??one(n,WP,'anchor');const graphic=one(drawing,A,'graphic'),data=one(graphic,A,'graphicData'),pic=data&&childElements(data).find(c=>c.localName==='pic'),blip=one(pic&&childElements(pic).find(c=>c.localName==='blipFill'),A,'blip');
      const image=i.image(d,main,blip);if(!image)continue;const extent=one(drawing,WP,'extent'),w=bounded(attr(extent,'cx'),1,2147483647)??image.pixelWidth*9525,h=bounded(attr(extent,'cy'),1,2147483647)??image.pixelHeight*9525,scale=Math.min(1,available/w,pageHeight*.7/h);
      runs.push({id:i.id('image'),type:'image',resourceId:image.id,width:Math.max(1,Math.round(w*scale)),height:Math.max(1,Math.round(h*scale))});if(scale!==1||one(n,WP,'anchor'))i.losses.formatting++;
     }else if(!is(n,W,'rPr')){if(is(n,W,'object')||is(n,W,'pict'))i.losses.objects++;else i.losses.structure++;}
    }return;
   }
   if(!['bookmarkStart','bookmarkEnd','proofErr'].includes(e.localName??''))i.losses.structure++;
  }
  walk(p);return {id:i.id('p'),type:'paragraph',...(Object.keys(style).length?{style}:{}),runs:runs.length?runs:[{id:i.id('run'),type:'text',text:''}]};
 }
 function table(t:Element):WriterBlock[]{
  const rows=select(t,W,'tr'),grid=select(one(t,W,'tblGrid'),W,'gridCol');need(rows.length<=500,'Table row budget','limit');
  const cells=rows.map(r=>select(r,W,'tc'));const spans=(c:Element)=>Math.max(1,Math.floor(bounded(wa(one(one(c,W,'tcPr'),W,'gridSpan'),'val'),1,64)??1));
  const cols=Math.max(grid.length,...cells.map(r=>r.reduce((n,c)=>n+spans(c),0)));need(cols>0&&cols<=64&&rows.length*cols<=10000,'Table cell budget','limit');
  const sourceWidths=grid.length===cols?grid.map(c=>bounded(wa(c,'w'),1,31680)??1):Array(cols).fill(1),total=sourceWidths.reduce((a,b)=>a+b,0),twips=Math.floor(pageWidth/635);
  // Retain a rectangular native table. Very narrow columns are normalized
  // to keep every cell editable and inside the page.
  const safeWidths=sourceWidths.map(v=>Math.max(240,Math.floor(v*Math.min(1,twips/total)))),sum=safeWidths.reduce((a,b)=>a+b,0);
  if(sum>twips||!rows.length){i.losses.structure++;return cells.flatMap(r=>r.flatMap(c=>select(c,W,'p').map(p=>paragraph(p,pageWidth))));}
  const out:Table={id:i.id('table'),type:'table',columnWidths:safeWidths.map(n=>n*635),cellPadding:{top:38100,bottom:38100,left:38100,right:38100},border:{width:6350,color:black()},rows:[]};
  const blank=()=>({id:i.id('cell'),blocks:[{id:i.id('p'),type:'paragraph' as const,runs:[{id:i.id('r'),type:'text' as const,text:''}]}]});
  for(const row of cells){
   const rr:Table['rows'][number]={id:i.id('row'),cells:[]};let col=0;
   for(const c of row){const span=spans(c),width=out.columnWidths.slice(col,col+span).reduce((a,b)=>a+b,0);need(col+span<=cols,'Invalid table spans','invalid');const blocks=select(c,W,'p').map(p=>paragraph(p,Math.max(1,width-76200)));
    // Nested tables and vertical merge metadata are explicitly simplified;
    // retain nested textual paragraphs rather than hiding source values.
    for(const nested of select(c,W,'tbl')){i.losses.structure++;for(const r of select(nested,W,'tr'))for(const cc of select(r,W,'tc'))for(const p of select(cc,W,'p'))blocks.push(paragraph(p,Math.max(1,width-76200)));}
    const anchor:Table['rows'][number]['cells'][number]={id:i.id('cell'),blocks:blocks.length?blocks:blank().blocks,...(span>1?{merge:{rows:1,columns:span}}:{})};rr.cells.push(anchor);
    for(let x=1;x<span;x++)rr.cells.push({id:i.id('cell'),blocks:[],coveredBy:anchor.id});col+=span;
    if(one(one(c,W,'tcPr'),W,'vMerge'))i.losses.structure++;
   }
   while(rr.cells.length<cols)rr.cells.push(blank());out.rows.push(rr);
  }
  i.losses.formatting++;return [out];
 }
 const blocks:WriterBlock[]=[];
 function walkBody(e:Element):void{for(const n of childElements(e)){if(is(n,W,'p'))blocks.push(paragraph(n,pageWidth));else if(is(n,W,'tbl'))blocks.push(...table(n));else if(is(n,W,'sdt')||is(n,W,'sdtContent')||is(n,W,'ins')||is(n,W,'customXml'))walkBody(n);else if(!is(n,W,'sectPr'))i.losses.structure++;need(blocks.length<=10000,'Block budget','limit');}}
 walkBody(body);need(blocks.length>0,'No supported Word body content');sec.blocks=blocks;return d;
}
function drawFont(pr:Element|undefined):TextStyle{const s:TextStyle={};if(!pr)return s;const n=bounded(attr(pr,'sz'),100,163800);if(n!==undefined)s.fontSize=Math.round(n)*127;family(s,attr(one(pr,A,'latin'),'typeface'));for(const [tag,key]of [['b','bold'],['i','italic']] as const)if(attr(pr,tag)!==undefined)s[key]=on(attr(pr,tag));if(attr(pr,'u')!==undefined)s.underline=attr(pr,'u')!=='none';const col=rgb(attr(one(one(pr,A,'solidFill'),A,'srgbClr'),'val'));if(col)s.color=col;return s;}
function recoverSlides(i:Importer,id:string,title:string):SlidesDocument{
 const main=i.pkg.mainPart!,root=i.root(main,P,'presentation');i.protection(root,P,['modifyVerifier']);const d=createDocument('slides',id,title);d.defaultTextStyle={fontFamily:'Arial',fontSize:228600,color:black()};
 const sz=one(root,P,'sldSz'),w=bounded(attr(sz,'cx'),1,51206400),h=bounded(attr(sz,'cy'),1,51206400);if(w&&h)d.size={width:Math.round(w),height:Math.round(h)};
 const refs=select(one(root,P,'sldIdLst',true),P,'sldId');need(refs.length>0&&refs.length<=500,'Slide budget','limit');d.slides=[];const seen=new Set<string>();
 function geom(xfrm:Element|undefined):Geometry|undefined{const o=one(xfrm,A,'off'),e=one(xfrm,A,'ext');const x=bounded(attr(o,'x'),-2147483647,2147483647),y=bounded(attr(o,'y'),-2147483647,2147483647),width=bounded(attr(e,'cx'),1,2147483647),height=bounded(attr(e,'cy'),1,2147483647);if(x===undefined||y===undefined||width===undefined||height===undefined)return;return {x:Math.round(x),y:Math.round(y),width:Math.round(width),height:Math.round(height),rotation:Math.round(bounded(attr(xfrm,'rot'),-21600000,21600000)??0)};}
 const xfrm=(shape:Element)=>one(one(shape,P,'spPr')??one(shape,P,'grpSpPr'),A,'xfrm')??one(shape,P,'xfrm');
 const fill=(e:Element|undefined)=>rgb(attr(one(one(e,A,'solidFill'),A,'srgbClr'),'val'));
 function ph(shape:Element){const nv=one(shape,P,'nvSpPr');return one(one(nv,P,'nvPr'),P,'ph');}
 for(const ref of refs){
  i.check();const part=i.part(main,ref.getAttributeNS(R,'id')??undefined,'slide')!;need(!seen.has(part),'Duplicate slide','invalid');seen.add(part);
  const slide=i.root(part,P,'sld'),cs=one(slide,P,'cSld',true)!,tree=one(cs,P,'spTree',true)!;if(off(attr(slide,'show')))i.losses.visibility++;
  const layoutPath=i.related(part,'slideLayout');let template:Element[]=[];
  if(layoutPath){const layout=i.root(layoutPath,P,'sldLayout');template=select(one(one(layout,P,'cSld'),P,'spTree'),P,'sp');const masterPath=i.related(layoutPath,'slideMaster');if(masterPath){const master=i.root(masterPath,P,'sldMaster');template.push(...select(one(one(master,P,'cSld'),P,'spTree'),P,'sp'));}}
  const shapes:Shape[]=[];let ordinal=0;
  const fallback=():Geometry=>({x:Math.round(d.size.width*.07),y:Math.round(d.size.height*(.06+(.14*(ordinal++%6)))),width:Math.round(d.size.width*.86),height:Math.round(d.size.height*.13),rotation:0});
  function geometry(shape:Element):Geometry{
   const direct=geom(xfrm(shape));if(direct)return direct;
   const p=ph(shape);if(p){const idx=attr(p,'idx')??'0',type=attr(p,'type')??'obj';const match=template.find(t=>{const v=ph(t);return v&&(attr(v,'idx')??'0')===idx;})??template.find(t=>{const v=ph(t);return v&&(attr(v,'type')??'obj')===type;});if(match){const g=geom(xfrm(match));if(g)return g;}}
   i.losses.formatting++;return fallback();
  }
  function runs(body:Element){const out:Extract<Shape,{type:'text'}>['runs']=[];const ps=select(body,A,'p');for(const [index,p]of ps.entries()){
   const pp=one(p,A,'pPr'),base=drawFont(one(pp,A,'defRPr')),al=alignment(attr(pp,'algn'));if(al)base.alignment=al;
   let had=false;
   for(const item of childElements(p)){
    if(is(item,A,'r')||is(item,A,'fld')){const t=one(item,A,'t');if(!t)continue;const v=i.charge(clean(scalar(t),1000000));out.push({id:i.id('run'),type:'text',text:v,style:{...base,...drawFont(one(item,A,'rPr'))}});had=true;}
    else if(is(item,A,'br')){out.push({id:i.id('run'),type:'text',text:'\u2028',style:base});had=true;}
   }
   if(!had)out.push({id:i.id('run'),type:'text',text:'',style:base});
   if(index<ps.length-1)out.push({id:i.id('run'),type:'text',text:'\n',style:base});
  }return out.length?out:[{id:i.id('run'),type:'text' as const,text:''}];}
  function table(shape:Element,t:Element,g:Geometry):Shape|undefined{
   const rows=select(t,A,'tr'),cols=select(one(t,A,'tblGrid'),A,'gridCol');if(!rows.length||!cols.length||rows.length>200||cols.length>64||rows.length*cols.length>2000){i.losses.objects++;return;}
   const texts=rows.map(r=>select(r,A,'tc').map(c=>{const body=one(c,A,'txBody');return body?runs(body).map(r=>r.text).join('').replaceAll('\u2028','\n'):'';}));
   if(texts.some(r=>r.length!==cols.length||r.some(s=>s.length>4096))){i.losses.objects++;return;}
   const widths=cols.map(c=>Math.round(bounded(attr(c,'w'),1,2147483647)??g.width/cols.length)),heights=rows.map(r=>Math.round(bounded(attr(r,'h'),1,2147483647)??g.height/rows.length));
   const table:SlideTableData={styleId:DEFAULT_SLIDE_TABLE_STYLE,columnWidths:widths,rowHeights:heights,cells:texts,firstRow:on(attr(one(t,A,'tblPr'),'firstRow')),bandRow:on(attr(one(t,A,'tblPr'),'bandRow'))};
   i.losses.formatting++;return {id:i.id('table'),type:'table',geometry:{...g,rotation:0,width:widths.reduce((a,b)=>a+b,0),height:heights.reduce((a,b)=>a+b,0)},table};
  }
  function walk(node:Element,dest:Shape[],depth=0){
   need(depth<=16,'Group depth','limit');
   for(const shape of childElements(node)){
    i.check();if(shape.namespaceURI!==P){i.losses.objects++;continue;}
    if(is(shape,P,'sp')){
     const body=one(shape,P,'txBody'),props=one(shape,P,'spPr'),g=geometry(shape),color=fill(props),line=one(props,A,'ln'),stroke=fill(line),paint={...(color?{fill:color}:{}),...(stroke?{stroke:{color:stroke,width:Math.round(bounded(attr(line,'w'),0,12700000)??12700)}}:{})};
     if(body&&select(body,A,'p').length){dest.push({id:i.id('text'),type:'text',geometry:g,runs:runs(body),...paint});}
     else{const kind=attr(one(props,A,'prstGeom'),'prst');const allowed=['rect','ellipse','line','roundRect','triangle','diamond','parallelogram'];if(kind&&allowed.includes(kind))dest.push({id:i.id('shape'),type:kind as 'rect',geometry:g,...paint});else{i.losses.objects++;}}
    }else if(is(shape,P,'pic')){
     const image=i.image(d,part,one(one(shape,P,'blipFill'),A,'blip'));if(image)dest.push({id:i.id('pic'),type:'image',geometry:geometry(shape),resourceId:image.id});
    }else if(is(shape,P,'graphicFrame')){
     const t=one(one(one(shape,A,'graphic'),A,'graphicData'),A,'tbl');if(t){const result=table(shape,t,geometry(shape));if(result)dest.push(result);}else i.losses.objects++;
    }else if(is(shape,P,'grpSp')){
     const g=geometry(shape),xf=xfrm(shape),o=one(xf,A,'chOff'),e=one(xf,A,'chExt'),x=bounded(attr(o,'x'),-2147483647,2147483647),y=bounded(attr(o,'y'),-2147483647,2147483647),width=bounded(attr(e,'cx'),1,2147483647),height=bounded(attr(e,'cy'),1,2147483647);
     const children:Shape[]=[];walk(shape,children,depth+1);
     if(children.length&&x!==undefined&&y!==undefined&&width!==undefined&&height!==undefined)dest.push({id:i.id('group'),type:'group',geometry:g,childSpace:{x:Math.round(x),y:Math.round(y),width:Math.round(width),height:Math.round(height)},children});else{dest.push(...children);i.losses.structure++;}
    }else if(!['nvGrpSpPr','grpSpPr'].includes(shape.localName??''))i.losses.objects++;
   }
  }
  walk(tree,shapes);d.slides.push({id:i.id('slide'),background:fill(one(one(cs,P,'bg'),P,'bgPr'))??white(),shapes});
 }
 return d;
}
/** A recovery copy is only offered after it has been encoded by the normal
 * native writer and reopened. Never expose a preview-only or truncated
 * model as a saveable native document. */
export function recoverEditableOffice(bytes:Uint8Array,documentId:string,title:string,options:ContainerOptions={}):EditableOfficeCopy{
 need(bytes.byteLength<=MAX,'Source size budget','limit');
 const pkg=openOpc(bytes,options),format=pkg.kind;need(pkg.mainPart&&pkg.conformance==='transitional'&&(format==='docx'||format==='xlsx'||format==='pptx'),'Unsupported copy source');
 need(!pkg.hasMacros&&!pkg.hasSignatures,'Active or signed document','unsafe');
 for(const rels of pkg.relationships.values())for(const rel of rels)if(rel.mode==='External')need(rel.type===R+'/hyperlink','External dependency cannot be imported safely','unsafe');
 const importer=new Importer(pkg,options);importer.losses.formatting++; // native theme/metadata/unsupported properties are not exact
 // Check protection markers anywhere in recognized document/worksheet/slide
 // parts, including inactive compatibility branches, before projection.
 // This is not a repair mechanism for access restrictions or encryption.
 for(const [path,data]of pkg.parts){
  const type=pkg.contentTypes.get(path)??'';
  if(!/(?:wordprocessingml\.(?:document\.main|settings)|spreadsheetml\.(?:sheet\.main|worksheet)|presentationml\.(?:presentation\.main|slide))\+xml$/.test(type))continue;
  const doc=parseXml(data,options),stack=[doc.documentElement!];
  while(stack.length){const e=stack.pop()!;const n=e.localName??'';
   if(e.namespaceURI===W&&['documentProtection','writeProtection','permStart','permEnd'].includes(n))need(false,'Explicit Word protection','unsafe');
   if(e.namespaceURI===W&&n==='lock')need(!['sdtLocked','contentLocked','sdtContentLocked'].includes(wa(e,'val')??''),'Locked Word content','unsafe');
   if(e.namespaceURI===S&&['workbookProtection','sheetProtection','protectedRanges'].includes(n))need(!e.attributes.length&&!childElements(e).length&&!e.textContent?.trim(),'Explicit spreadsheet protection','unsafe');
   if(e.namespaceURI===P&&n==='modifyVerifier')need(false,'Explicit presentation protection','unsafe');
   stack.push(...childElements(e));
  }
 }
 for(const rels of pkg.relationships.values())for(const rel of rels){
  if([R+'/header',R+'/footer',R+'/footnotes',R+'/endnotes',R+'/comments',R+'/notesSlide'].includes(rel.type))importer.losses.structure++;
 }

 let model:OfficeDocument=format==='xlsx'?recoverSheets(importer,documentId,title):format==='docx'?recoverWord(importer,documentId,title):recoverSlides(importer,documentId,title);
 model=validateDocument(model);
 // Do not offer a misleading empty editable file when all visible content
 // was in unsupported objects. Genuine empty source documents are allowed.
 if(importer.losses.objects||importer.losses.structure){
  const meaningful=model.kind==='sheets'?model.sheets.some(s=>Object.values(s.cells).some(c=>c.value.kind!=='blank')):
   model.kind==='slides'?model.slides.some(s=>s.shapes.length>0):
   model.sections.some(s=>s.blocks.some(b=>b.type==='table'||b.type==='paragraph'&&b.runs.some(r=>r.type==='image'||r.type==='text'&&r.text.length)));
  need(meaningful,'No meaningful editable content recovered');
 }
 const generated=model.kind==='sheets'?writeSheetsXlsx(model):model.kind==='writer'?writeWriterDocx(model):writeSlidesPptx(model);
 need(generated.byteLength<=MAX,'Editable copy output budget','limit');
 const canonical=format==='xlsx'?openSheetsXlsx(generated,documentId,title).document:format==='docx'?openWriterDocx(generated,documentId,title).document:openSlidesPptx(generated,documentId,title).document;
 need(new TextEncoder().encode(JSON.stringify(canonical)).byteLength<=MAX-1024,'Editable copy model budget','limit');
 return {format,document:validateDocument(canonical),losses:importer.losses};
}
