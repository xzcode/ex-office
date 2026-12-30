// SPDX-License-Identifier: MIT
import { EMU_PER_CSS_PIXEL, EMU_PER_POINT, EMU_PER_TWIP, graphemeBoundaries, OfficeError } from '@office-ex/contracts';
import { WRITER_HIGHLIGHTS, resolveTextStyle, writerEffectiveStyle, inlineText, paragraphBoundaries, OBJECT_REPLACEMENT, type DocumentSnapshot, type DocumentCommand, type DeepReadonly, type TextStyle, type WriterDocument, type WriterStoryParagraph, type WriterStoryVariant, type WriterBlock, type Paragraph, type Table, type ImageResource } from '@office-ex/core';
import { paragraphText, replaceParagraphRange, splitParagraphRange, joinParagraphs, formatParagraphRange, setParagraphAlignment, setParagraphNamedStyle, setCharacterNamedStyle, insertWriterPageBreak, paragraphEditDiff, insertTableAfter, insertTableRow, deleteTableRow, insertTableColumn, deleteTableColumn, resizeTableColumn, setTableBorder, deleteTable, tableCellLocation, hasMergedTableCells, mergeTableCells, splitTableCell, insertImageAfter, insertImageAt, resizeInlineImage, removeInlineImage, moveWriterImageToOwnParagraph, setWriterImageFloat, writerPictureFloatBounds, setWriterPage, splitWriterSectionAfter, effectivePageStory, setWriterPageStory, setParagraphMetrics, setWriterList, restartWriterList, setParagraphDirection, locateParagraph, writerTextGroup, textGroupPoint, textGroupOffset, replaceWriterRange, resolveWriterRange, formatWriterRange, type WriterRange, type WriterPoint, type WriterTextGroup } from '@office-ex/writer';
import { layoutWriter, writerScriptMetrics, hitTestWriterPage, writerCaretBox, writerSelectionBoxes, type WriterLayout } from '@office-ex/render';
import type { MessageKey } from '@office-ex/i18n';
import { CanvasFontMetrics } from './font-metrics.js';
import {nativeWriterPage,type NativePageCache,type NativeWriterController} from './native-writer-page.js';
import {installRibbon,ribbonNodes,type RibbonState} from './office-ribbon.js';
import {openOfficeContextMenu,type ContextCommand} from './office-context-menu.js';
import {WriterPaginationEngine} from '@office-ex/render';
import {findWriterText,replaceWriterText,clearWriterCharacterFormatting,copyWriterTextFormat,changeWriterCase,setWriterParagraphFormatting,setWriterParagraphMetrics,writerStatistics,type WriterCaseMode,type WriterStatistics,typingTemplate,writerOutline,setWriterOutlineLevel,applyWriterParagraphStyle,createWriterStyleFromSelection,renameWriterCustomStyle,updateWriterCustomStyle,deleteWriterCustomStyle,writerCustomStyleUsed,stepWriterFontSize,setWriterPages,linkWriterPageStory,clearWriterPageStory,setWriterPageNumberStart,setWriterTableWidth,distributeWriterTableColumns,setWriterTablePadding,resizeInlineImageHeight,fitWriterImage,DEFAULT_TABLE_PADDING} from '@office-ex/writer';
import {documentFindDialog,documentFindShortcut,type DocumentFindState} from './document-find-dialog.js';
import {registerWorkspaceCleanup} from './workspace-lifecycle.js';

export interface WriterViewState extends RibbonState{pageZoom?:number;paragraphId?:string;start:number;end:number;pageIndex:number;focus?:boolean;continuous?:boolean;groupRange?:WriterRange;pageSectionId?:string;pageMode?:boolean;pageRange?:WriterRange;nativeCache?:NativePageCache;pagination?:WriterPaginationEngine;find?:DocumentFindState;navigationMode?:'pages'|'outline';typingFormat?:{point:WriterPoint;revision:number;style:TextStyle};copiedTextFormat?:{documentId:string;legacy:boolean;style:TextStyle};formatBrush?:{revision:number;style:TextStyle}}
export interface WriterHost{
  snapshot():DocumentSnapshot;
  execute(command:DocumentCommand):boolean;
  render():void;
  error(error:unknown):void;
  composing():boolean;
  setComposing(value:boolean):void;
  t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;
  number(value:number):string;
  prepareImage(bytes:Uint8Array):Promise<ImageResource>;
  isCurrent():boolean;
  legacyWriter?:boolean;
}
function node<K extends keyof HTMLElementTagNameMap>(tag:K,value='',className?:string):HTMLElementTagNameMap[K]{
  const n=document.createElement(tag);n.textContent=value;if(className)n.className=className;return n;
}
function modelOf(snapshot:DocumentSnapshot):DeepReadonly<WriterDocument>{
  if(snapshot.document.kind!=='writer')throw new Error('Expected Writer snapshot');return snapshot.document;
}
function inputId(index:number):string{return index===0?'draft-text':'writer-paragraph-'+index;}
function button(label:string,fn:()=>void,id?:string):HTMLButtonElement{
  const b=node('button',label);b.type='button';if(id)b.id=id;b.onclick=fn;return b;
}
function nearestBoundary(value:string,offset:number):number{
  const b=graphemeBoundaries(value);let best=0;
  for(const n of b){if(Math.abs(n-offset)<Math.abs(best-offset))best=n;}
  return best;
}
function safeColor(style:DeepReadonly<TextStyle>):string{
  const c=style.color;return c?.kind==='rgba'?'rgba('+c.red+','+c.green+','+c.blue+','+c.alpha/255+')':'#20242c';
}
export function writerWorkspace(host:WriterHost,state:WriterViewState):HTMLElement{
  state.pageMode??=true;
  const pageMode=state.pageMode;
  if(pageMode&&state.focus&&state.paragraphId){
    state.pageRange={anchor:{paragraphId:state.paragraphId,offset:state.start},focus:{paragraphId:state.paragraphId,offset:state.end}};state.focus=false;
  }
  let native:NativeWriterController|undefined;
  const root=node('div','','writer-workspace');
  const controls=node('div','','writer-controls'),panes=node('div','','writer-panes');
  const edit=node('section','','writer-edit-pane'),preview=node('section','','writer-preview-pane');
  const inputs=new Map<string,HTMLTextAreaElement>();
  const t=host.t;
  const wordStatus=button('',()=>showStatistics(),'writer-word-count-status');wordStatus.className='writer-word-count-status';
  const statusBar=node('div','','writer-edit-status');statusBar.append(wordStatus);
  let countedContent:string|undefined,documentStatistics:WriterStatistics|undefined;
  controls.setAttribute('role','toolbar');controls.setAttribute('aria-label',t('writerFormatting'));
  const note=node('p',t('writerEditNote'),'muted');root.append(controls,note,panes);panes.append(edit,preview);
  edit.append(node('h2',t('textLabel')));preview.append(node('h2',t('writerPagePreview')));
  const pageBar=node('div','','writer-pagebar'),pageText=node('span','');
  const canvas=node('canvas','','writer-page-canvas');canvas.id='writer-page-preview';canvas.setAttribute('role','img');canvas.setAttribute('aria-label',t('writerPagePreview'));
  const layoutNote=node('p',t('writerEstimated'),'muted');
  const previous=button(t('writerPreviousPage'),()=>{state.pageIndex=Math.max(0,state.pageIndex-1);paint();},'writer-previous-page');
  const next=button(t('writerNextPage'),()=>{if(layout)state.pageIndex=Math.min(layout.pages.length-1,state.pageIndex+1);paint();},'writer-next-page');
  previous.disabled=true;next.disabled=true;pageBar.append(previous,pageText,next);preview.append(pageBar,canvas,layoutNote);
  let layout:DeepReadonly<WriterLayout>|undefined, timer:ReturnType<typeof setTimeout>|undefined;
  const provider=new CanvasFontMetrics();
  const pagination=state.pagination??=new WriterPaginationEngine();
  let continuousRange:WriterRange|undefined,continuousPick:((id:string,offset:number)=>boolean)|undefined;
  const decodedImages=new Map<string,HTMLImageElement>();
  function raster(resourceId:string):HTMLImageElement|undefined{
    const prior=decodedImages.get(resourceId);if(prior)return prior;
    const r=modelOf(host.snapshot()).resources[resourceId];if(!r?.dataBase64||!(r.mimeType==='image/png'||r.mimeType==='image/jpeg'))return undefined;
    const image=new Image();decodedImages.set(resourceId,image);image.onload=()=>paint();image.onerror=()=>{if(root.isConnected)layoutNote.textContent=t('writerPreviewUnavailable');};image.src='data:'+r.mimeType+';base64,'+r.dataBase64;return image;
  }
  function activeParagraph(){return state.paragraphId?inputs.get(state.paragraphId):undefined;}
  function paragraphBoundary(id:string,offset:number):number{
    const p=locateParagraph(host.snapshot(),id).paragraph;let best=0;
    for(const n of paragraphBoundaries(p))if(Math.abs(n-offset)<Math.abs(best-offset))best=n;
    return best;
  }
  function select(id:string,start:number,end=start,focus=false):void{
    if(pageMode){
      const a=paragraphBoundary(id,start),b=paragraphBoundary(id,end);state.pageRange={anchor:{paragraphId:id,offset:a},focus:{paragraphId:id,offset:b}};
      state.paragraphId=id;state.start=Math.min(a,b);state.end=Math.max(a,b);native?.setRange(state.pageRange,focus);syncControls();return;
    }
    const input=inputs.get(id);if(!input)return;
    const a=paragraphBoundary(id,start),b=paragraphBoundary(id,end);
    state.paragraphId=id;state.start=Math.min(a,b);state.end=Math.max(a,b);
    input.setSelectionRange(Math.min(a,b),Math.max(a,b));if(focus)input.focus({preventScroll:true});state.paragraphId=id;state.start=Math.min(a,b);state.end=Math.max(a,b);
    syncControls();follow();paint();
  }
  function readSelection(input:HTMLTextAreaElement,id:string):void{
    if(host.composing())return;
    state.paragraphId=id;state.start=input.selectionStart;state.end=input.selectionEnd;syncControls();follow();paint();
  }
  function follow():void{
    if(layout&&state.paragraphId){const caret=writerCaretBox(layout,{paragraphId:state.paragraphId,offset:state.end},state.pageIndex);if(caret)state.pageIndex=caret.pageIndex;}
  }
  function paintUnderline(ctx:CanvasRenderingContext2D,style:DeepReadonly<TextStyle>,x:number,y:number,width:number,thickness:number):void{
    if(!style.underline||width<=0)return;
    const mode=style.writerUnderlineStyle;
    if(!mode||mode==='double'){ctx.fillRect(x,y,width,thickness);if(mode==='double')ctx.fillRect(x,y+2*thickness,width,thickness);return;}
    ctx.save();ctx.strokeStyle=ctx.fillStyle;ctx.lineWidth=thickness;ctx.beginPath();
    if(mode==='wave'){const step=Math.max(2,thickness*2),segments=Math.min(4096,Math.max(1,Math.ceil(width/step)));ctx.moveTo(x,y);for(let i=1;i<=segments;i++){const dx=width*i/segments;ctx.lineTo(x+dx,y+(i===segments?0:i%2?thickness:-thickness));}}
    else{ctx.setLineDash(mode==='dotted'?[thickness,thickness*2]:[thickness*4,thickness*2]);ctx.moveTo(x,y);ctx.lineTo(x+width,y);}
    ctx.stroke();ctx.restore();
  }
  function paint():void{
    if(!root.isConnected||!layout||layout.revision!==host.snapshot().revision)return;
    state.pageIndex=Math.max(0,Math.min(state.pageIndex,layout.pages.length-1));const page=layout.pages[state.pageIndex]!;
    const scale=Math.min(1,1200/(page.width/EMU_PER_CSS_PIXEL),1600/(page.height/EMU_PER_CSS_PIXEL));
    canvas.width=Math.max(1,Math.round(page.width/EMU_PER_CSS_PIXEL*scale));canvas.height=Math.max(1,Math.round(page.height/EMU_PER_CSS_PIXEL*scale));
    const ctx=canvas.getContext('2d');if(!ctx)return;
    ctx.fillStyle='#fff';ctx.fillRect(0,0,canvas.width,canvas.height);
    const unit=EMU_PER_CSS_PIXEL,px=(value:number)=>value/unit;
    ctx.setTransform(canvas.width/px(page.width),0,0,canvas.height/px(page.height),0,0);
    ctx.save();ctx.beginPath();ctx.rect(px(page.margins.left),px(page.margins.top),px(page.width-page.margins.left-page.margins.right),px(page.height-page.margins.top-page.margins.bottom));ctx.clip();
    for(const line of page.lines)for(const fragment of line.fragments){
      const highlight=fragment.style.writerHighlight&&WRITER_HIGHLIGHTS[fragment.style.writerHighlight];const shade=fragment.style.writerShading;if(highlight){ctx.fillStyle=highlight;ctx.fillRect(px(fragment.x),px((line.baseline-writerScriptMetrics(fragment.style).shift)-fragment.request.size*0.82),px(fragment.width),px(fragment.request.size));}else if(shade?.kind==='rgba'){ctx.fillStyle=safeColor({color:shade});ctx.fillRect(px(fragment.x),px((line.baseline-writerScriptMetrics(fragment.style).shift)-fragment.request.size*0.82),px(fragment.width),px(fragment.request.size));}
    }
    if(state.paragraphId){
      try{
        ctx.fillStyle='#dce8ff';
        const segments=continuousRange?resolveWriterRange(host.snapshot(),continuousRange).segments:[{paragraphId:state.paragraphId,start:state.start,end:state.end}];
        for(const seg of segments)for(const rect of writerSelectionBoxes(layout,seg.paragraphId,seg.start,seg.end))if(rect.pageIndex===state.pageIndex)ctx.fillRect(px(rect.x),px(rect.y),px(rect.width),px(rect.height));
      }catch{/* Native textarea may temporarily select inside a grapheme. Never mutate source. */}
    }
    for(const cell of page.tableCells){
      const border=cell.border;
      if(border){ctx.strokeStyle=safeColor({color:border.color});ctx.lineWidth=Math.max(0.35,px(border.width));ctx.strokeRect(px(cell.x),px(cell.y),px(cell.width),px(cell.height));}
    }
    for(const item of page.images){const img=raster(item.resourceId);if(img?.complete&&img.naturalWidth)ctx.drawImage(img,px(item.x),px(item.y),px(item.width),px(item.height));else{ctx.fillStyle='#eef1f5';ctx.fillRect(px(item.x),px(item.y),px(item.width),px(item.height));}}
    ctx.textBaseline='alphabetic';ctx.textAlign='left';ctx.direction='ltr';
    for(const line of page.lines)for(const fragment of line.fragments){
      const r=fragment.request,family=/^(sans-serif|serif|monospace|system-ui)$/.test(r.family)?r.family:JSON.stringify(r.family);
      ctx.font=(r.italic?'italic ':'')+(r.bold?'bold ':'')+px(r.size)+'px '+family;
      ctx.letterSpacing=px(r.characterSpacing??0)+'px';ctx.fontKerning=r.kerning??'auto';ctx.fillStyle=safeColor(fragment.style);ctx.fillText(fragment.text,px(fragment.x),px((line.baseline-writerScriptMetrics(fragment.style).shift)));
      if(fragment.style.writerStrike)ctx.fillRect(px(fragment.x),px((line.baseline-writerScriptMetrics(fragment.style).shift)-r.size*0.28),px(fragment.width),Math.max(0.5,px(r.size*0.05)));
      paintUnderline(ctx,fragment.style,px(fragment.x),px((line.baseline-writerScriptMetrics(fragment.style).shift)+r.size*0.06),px(fragment.width),Math.max(0.5,px(r.size*0.05)));
    }
    for(const line of page.lines)if(line.bottomBorder){const b=line.bottomBorder;ctx.fillStyle=safeColor({color:b.rule.color});ctx.fillRect(px(b.x),px(line.y+line.height-b.rule.width),px(b.width),px(b.rule.width));}
    for(const line of page.lines)if(line.listMarker){const marker=line.listMarker,r=marker.request,family=/^(sans-serif|serif|monospace|system-ui)$/.test(r.family)?r.family:JSON.stringify(r.family);ctx.font=(r.italic?'italic ':'')+(r.bold?'bold ':'')+px(r.size)+'px '+family;ctx.letterSpacing='0px';ctx.fontKerning=r.kerning??'auto';ctx.fillStyle=safeColor(marker.style);ctx.fillText(marker.text,px(marker.x),px(line.baseline));}
    if(state.paragraphId&&state.start===state.end){
      const caret=writerCaretBox(layout,{paragraphId:state.paragraphId,offset:state.end},state.pageIndex);
      if(caret?.pageIndex===state.pageIndex){ctx.fillStyle='#245bca';ctx.fillRect(px(caret.x),px(caret.y),Math.max(1,px(page.width/canvas.width*1.5)),px(caret.height));}
    }
    ctx.restore();
    for(const story of page.runningStories??[]){
      const f=story.fragment;if(!f||story.baseline===undefined)continue;
      const r=f.request,family=/^(sans-serif|serif|monospace|system-ui)$/.test(r.family)?r.family:JSON.stringify(r.family);
      ctx.font=(r.italic?'italic ':'')+(r.bold?'bold ':'')+px(r.size)+'px '+family;ctx.textBaseline='alphabetic';ctx.textAlign='left';ctx.direction=r.direction;
      const highlight=f.style.writerHighlight&&WRITER_HIGHLIGHTS[f.style.writerHighlight];const shade=f.style.writerShading;if(highlight){ctx.fillStyle=highlight;ctx.fillRect(px(f.x),px((story.baseline-writerScriptMetrics(f.style).shift)-r.size*0.82),px(f.width),px(r.size));}else if(shade?.kind==='rgba'){ctx.fillStyle=safeColor({color:shade});ctx.fillRect(px(f.x),px((story.baseline-writerScriptMetrics(f.style).shift)-r.size*0.82),px(f.width),px(r.size));}
      ctx.fillStyle=safeColor(f.style);ctx.fillText(f.text,px(f.x),px((story.baseline-writerScriptMetrics(f.style).shift)));
      if(f.style.writerStrike)ctx.fillRect(px(f.x),px((story.baseline-writerScriptMetrics(f.style).shift)-r.size*0.28),px(f.width),Math.max(0.5,px(r.size*0.05)));
      paintUnderline(ctx,f.style,px(f.x),px((story.baseline-writerScriptMetrics(f.style).shift)+r.size*0.06),px(f.width),Math.max(0.5,px(r.size*0.05)));
    }
    pageText.textContent=t('writerPageNumber',{current:host.number(state.pageIndex+1),total:host.number(layout.pages.length)});
    previous.disabled=state.pageIndex===0;next.disabled=state.pageIndex===layout.pages.length-1;
    canvas.hidden=false;layoutNote.textContent=t('writerEstimated');
    if(layout.warnings.some(w=>w!=='writer.estimated-wrap'&&w!=='font.cluster-positions-estimated'))layoutNote.textContent+=' '+t('writerLayoutLimits');
  }
  function updateLayout():void{
    if(!root.isConnected||host.composing())return;
    try{
      const snapshot=host.snapshot();const result=pagination.layout(snapshot,provider,{maxPages:100,maxClusters:20000});
      if(host.snapshot().revision!==result.revision)return;
      layout=result;follow();paint();
    }catch{
      layout=undefined;canvas.hidden=true;previous.disabled=true;next.disabled=true;pageText.textContent='';layoutNote.textContent=t('writerPreviewUnavailable');
    }
  }
  function scheduleLayout():void{
    if(pageMode){native?.refresh();return;}
    if(timer!==undefined)clearTimeout(timer);
    // Derive layout from current revision after typing settles; never alter model state.
    timer=setTimeout(()=>{timer=undefined;updateLayout();},100);
  }
  canvas.onclick=e=>{
    if(!layout||host.composing()||layout.revision!==host.snapshot().revision)return;
    const page=layout.pages[state.pageIndex],box=canvas.getBoundingClientRect();if(!page||box.width<=0||box.height<=0)return;
    const hit=hitTestWriterPage(layout,state.pageIndex,{x:(e.clientX-box.left)/box.width*page.width,y:(e.clientY-box.top)/box.height*page.height});
    if(hit){if(continuousPick){if(!continuousPick(hit.paragraphId,hit.offset))return;}else if(inputs.has(hit.paragraphId))select(hit.paragraphId,hit.offset,hit.offset,true);}
  };
  function currentSelection(){
    if(pageMode){
      const range=native?.getRange()??state.pageRange;
      if(!range)return undefined;
      try{
        // Undo/redo can shorten a paragraph before the native page's scheduled
        // refresh normalizes the caret. Never use stale offsets to build ribbon state.
        resolveWriterRange(host.snapshot(),range);
        const p=locateParagraph(host.snapshot(),range.focus.paragraphId).paragraph;
        const a=range.anchor.paragraphId===p.id?range.anchor.offset:range.focus.offset,b=range.focus.offset;
        return {id:p.id,start:Math.min(a,b),end:Math.max(a,b),cross:range.anchor.paragraphId!==range.focus.paragraphId};
      }catch{return undefined;}
    }
    if(state.continuous&&continuousRange){
      const {anchor,focus}=continuousRange;const cross=anchor.paragraphId!==focus.paragraphId;
      return {id:focus.paragraphId,start:cross?focus.offset:Math.min(anchor.offset,focus.offset),end:cross?focus.offset:Math.max(anchor.offset,focus.offset),cross};
    }
    const input=activeParagraph();if(!input||!state.paragraphId)return undefined;
    const start=paragraphBoundary(state.paragraphId,input.selectionStart),end=paragraphBoundary(state.paragraphId,input.selectionEnd);
    return {id:state.paragraphId,start:Math.min(start,end),end:Math.max(start,end),cross:false};
  }
  function safe(fn:()=>void):void{try{fn();}catch(e){host.error(e);}}
  function editingRange():WriterRange|undefined{
    if(pageMode)return native?.getRange()??state.pageRange;
    if(state.continuous&&continuousRange)return continuousRange;
    const sel=currentSelection();return sel?{anchor:{paragraphId:sel.id,offset:sel.start},focus:{paragraphId:sel.id,offset:sel.end}}:undefined;
  }
  function restoreRange(range:WriterRange,refreshText=false):void{
    if(pageMode){state.pageRange=range;native?.setRange(range,true);return;}
    if(state.continuous){state.groupRange=range;state.paragraphId=range.focus.paragraphId;state.start=state.end=range.focus.offset;host.render();return;}
    const cross=range.anchor.paragraphId!==range.focus.paragraphId,a=cross?range.focus.offset:range.anchor.offset,b=range.focus.offset;
    state.paragraphId=range.focus.paragraphId;state.start=Math.min(a,b);state.end=Math.max(a,b);state.focus=true;
    if(refreshText){host.render();return;}
    select(state.paragraphId,state.start,state.end,true);scheduleLayout();
  }
  function selectedTextRange():WriterRange|undefined{
    const range=editingRange();
    return range&&(range.anchor.paragraphId!==range.focus.paragraphId||range.anchor.offset!==range.focus.offset)?range:undefined;
  }
  function applyCase(mode:WriterCaseMode):void{
    const range=selectedTextRange();if(!range||host.composing())return;
    const plan=changeWriterCase(host.snapshot(),range,mode,crypto.randomUUID());
    if(host.execute(plan.command))restoreRange(plan.range,true);
  }
  function cycleCase():void{
    const range=selectedTextRange();if(!range||host.composing())return;
    const text=resolveWriterRange(host.snapshot(),range).segments.map(s=>s.paragraph.runs.map(inlineText).join('').slice(s.start,s.end)).join(' ');
    applyCase(text===text.toLowerCase()?'upper':text===text.toUpperCase()?'title':'lower');
  }
  function clearCharacter():void{
    const range=selectedTextRange();if(range&&!host.composing()&&host.execute(clearWriterCharacterFormatting(host.snapshot(),range,crypto.randomUUID())))restoreRange(range,true);
  }
  function applyParagraphFormat(patch:Parameters<typeof setWriterParagraphFormatting>[2]):void{
    const range=editingRange();if(range&&!host.composing()&&host.execute(setWriterParagraphFormatting(host.snapshot(),range,patch)))restoreRange(range);
  }
  function stepSize(direction:'grow'|'shrink'):void{
    const range=selectedTextRange();if(range&&!host.composing()&&host.execute(stepWriterFontSize(host.snapshot(),range,direction,crypto.randomUUID())))restoreRange(range);
  }
  function statistics():WriterStatistics{
    const snap=host.snapshot();if(countedContent!==snap.contentId||!documentStatistics){documentStatistics=writerStatistics(snap);countedContent=snap.contentId;}
    return documentStatistics;
  }
  function showStatistics():void{
    if(host.composing()||root.querySelector('dialog[open]'))return;
    safe(()=>{
      const total=statistics(),range=selectedTextRange(),selected=range?writerStatistics(host.snapshot(),range):undefined;
      const dialog=node('dialog','','writer-statistics-dialog');dialog.id='writer-word-count-dialog';dialog.setAttribute('aria-labelledby','writer-word-count-title');
      const title=node('h2',t('writerWordCount'));title.id='writer-word-count-title';dialog.append(title,node('p',t('writerCountScope'),'muted'));
      const table=node('table'),head=node('tr');head.append(node('th'),node('th',t('writerCountDocument')));if(selected)head.append(node('th',t('writerCountSelection')));table.append(head);
      for(const [label,key]of [['writerCountWords','words'],['writerCountChars','characters'],['writerCountNoSpaces','charactersNoSpaces'],['writerCountParagraphs','paragraphs']] as const){
        const row=node('tr'),labelCell=node('th',t(label)),value=node('td',host.number(total[key]));labelCell.scope='row';value.dataset.statistic=key;row.append(labelCell,value);if(selected)row.append(node('td',host.number(selected[key])));table.append(row);
      }
      const close=button(t('close'),()=>dialog.close(),'writer-word-count-close');dialog.append(table,close);dialog.addEventListener('close',()=>dialog.remove(),{once:true});root.append(dialog);dialog.showModal();
    });
  }
  const actions:{button:HTMLButtonElement;range?:boolean;enabled?:()=>boolean}[]=[];
  const tableInputs:HTMLInputElement[]=[];
  const metricFields:HTMLInputElement[]=[];let nativeImageSync:(()=>void)|undefined;
  let styleGalleryButton:HTMLButtonElement|undefined,styleGalleryPreview:HTMLElement|undefined;
  function contextTable(){const id=state.paragraphId;if(!id)return undefined;const location=tableCellLocation(host.snapshot(),id);if(!location)return undefined;const table=modelOf(host.snapshot()).sections.flatMap(s=>s.blocks).find(b=>b.id===location.tableId);return table?.type==='table'?{...location,table}:undefined;}
  const formatFields:{element:HTMLInputElement|HTMLSelectElement;range:boolean}[]=[];
  function tool(key:MessageKey,id:string,fn:()=>void,range=false,enabled?:()=>boolean,parent:HTMLElement=controls):void{
    const b=button(t(key),()=>safe(fn),id);b.onmousedown=e=>e.preventDefault();actions.push({button:b,range,enabled});parent.append(b);
  }
  const typingControls=new Set(['writer-bold','writer-italic','writer-underline','writer-strike','writer-superscript','writer-subscript','writer-font-family','writer-font-size','writer-text-color','writer-shading','writer-shading-apply','writer-shading-clear','writer-highlight','writer-underline-style','writer-character-spacing','writer-kerning-threshold']);
  function selectedProperty(key:keyof TextStyle,expected:unknown):boolean{
    const selection=currentSelection();if(!selection)return false;
    if(!selection.cross&&selection.start===selection.end)return effectiveSelectedStyle()?.[key]===expected;
    const logical=editingRange();
    if(logical){
      const model=modelOf(host.snapshot()),range=logical;let count=0,all=true;
      for(const seg of resolveWriterRange(host.snapshot(),range).segments){
        const p=seg.paragraph,named=p.styleId??model.defaultParagraphStyleId,base=resolveTextStyle(model.defaultTextStyle,model.styles,named?[named]:[],p.style??{}).style;let offset=0;
        for(const r of p.runs){const end=offset+inlineText(r).length;if(r.type==='text'&&seg.start<seg.end&&offset<seg.end&&end>seg.start){count++;all=all&&resolveTextStyle(base,model.styles,r.styleId?[r.styleId]:[],r.style??{}).style[key]===expected;}offset=end;}
      }return count>0&&all;
    }
    if(selection.start===selection.end)return false;
    const doc=modelOf(host.snapshot());
    const p=selectedParagraph();
    if(!p||p.type!=='paragraph')return false;
    const base=resolveTextStyle(doc.defaultTextStyle,doc.styles,(p.styleId??doc.defaultParagraphStyleId)?[p.styleId??doc.defaultParagraphStyleId!]:[],p.style??{}).style;
    let cursor=0,selected=0,all=true;
    for(const r of p.runs){const end=cursor+inlineText(r).length;
      if(r.type==='text'&&cursor<selection.end&&end>selection.start){selected++;all=all&&resolveTextStyle(base,doc.styles,r.styleId?[r.styleId]:[],r.style??{}).style[key]===expected;}cursor=end;}
    return selected>0&&all;
  }
  function selectedStyle(key:'bold'|'italic'|'underline'|'writerStrike'):boolean{return selectedProperty(key,true);}
  function selectedParagraph(){
    const selection=currentSelection();if(!selection)return undefined;
    const doc=modelOf(host.snapshot());
    for(const section of doc.sections)for(const block of section.blocks){
      if(block.type==='paragraph'&&block.id===selection.id)return block;
      if(block.type==='table')for(const row of block.rows)for(const cell of row.cells)for(const p of cell.blocks)if(p.type==='paragraph'&&p.id===selection.id)return p;
    }
    return undefined;
  }
  function effectiveSelectedStyle():DeepReadonly<TextStyle>|undefined{
    const selection=currentSelection(),p=selectedParagraph();if(!selection||!p)return undefined;
    const doc=modelOf(host.snapshot()),base=writerEffectiveStyle(doc,p);
    let cursor=0;
    for(const r of p.runs){const end=cursor+inlineText(r).length;
      if(r.type==='text'&&selection.start<=end&&(selection.start<end||selection.start===selection.end)){
        const template=typingTemplate(r,pageMode?native?.getTypingStyle():undefined);
        return resolveTextStyle(base,doc.styles,template?.styleId?[template.styleId]:[],template?.style??{}).style;
      }cursor=end;
    }
    return resolveTextStyle(base,doc.styles,[],pageMode?native?.getTypingStyle()??{}:{}).style;
  }
  function syncControls():void{
    const selection=currentSelection();
    for(const action of actions)action.button.disabled=!selection||host.composing()||!!action.range&&selection.start===selection.end&&!selection.cross&&!(pageMode&&typingControls.has(action.button.id))||!!action.enabled&&!action.enabled();
    if(state.formatBrush&&state.formatBrush.revision!==host.snapshot().revision)state.formatBrush=undefined;
    root.classList.toggle('is-format-brush',!!state.formatBrush);root.querySelector('#writer-format-brush')?.setAttribute('aria-pressed',String(!!state.formatBrush));
    nativeImageSync?.();
    const tableContext=contextTable();
    for(const input of tableInputs){
      const mergeField=input.id==='writer-table-merge-rows'||input.id==='writer-table-merge-columns';
      input.disabled=host.composing()||!selection||(mergeField?!mergeAnchor():['writer-table-width','writer-table-total-width'].includes(input.id)?!tableContext:!!tableContext);
      if(mergeField&&tableContext&&document.activeElement!==input){
        const count=input.id==='writer-table-merge-rows'?tableContext.table.rows.length-tableContext.row:tableContext.table.columnWidths.length-tableContext.column;
        input.max=String(count);if(input.valueAsNumber>count)input.value=String(count);
      }
    }
    const mergeButton=root.querySelector<HTMLButtonElement>('#writer-table-merge');
    if(mergeButton)mergeButton.disabled=!selection||host.composing()||!canMerge();
    const width=root.querySelector<HTMLInputElement>('#writer-table-width');if(width&&document.activeElement!==width)width.value=tableContext?String(tableContext.table.columnWidths[tableContext.column]!/EMU_PER_POINT):'';
    const totalWidth=root.querySelector<HTMLInputElement>('#writer-table-total-width');
    if(totalWidth&&document.activeElement!==totalWidth)totalWidth.value=tableContext?String(tableContext.table.columnWidths.reduce((a,b)=>a+b,0)/EMU_PER_POINT):'';
    const border=root.querySelector<HTMLButtonElement>('#writer-table-border');if(border)border.setAttribute('aria-pressed',String(!!tableContext?.table.border));
    for(const field of formatFields)field.element.disabled=!selection||host.composing()||field.range&&selection.start===selection.end&&!selection.cross&&!(pageMode&&typingControls.has(field.element.id))||!!host.legacyWriter&&field.element.dataset.modernOnly==='true';
    const characterField=root.querySelector<HTMLSelectElement>('#writer-character-style');if(characterField&&(selection?.cross||characterField.options.length<=1))characterField.disabled=true;
    const paragraphField=root.querySelector<HTMLSelectElement>('#writer-paragraph-style');if(paragraphField&&paragraphField.options.length<=1)paragraphField.disabled=true;
    const style=effectiveSelectedStyle(),p=selectedParagraph();
    if(p){
      const paragraphStyle=writerEffectiveStyle(modelOf(host.snapshot()),p);
      const heading=root.querySelector<HTMLSelectElement>('#writer-heading-level');
      if(heading){heading.disabled=heading.disabled||!!tableContext;if(document.activeElement!==heading)heading.value=String(paragraphStyle.outlineLevel??9);}
      const customMode=root.querySelector<HTMLSelectElement>('#writer-custom-spacing-mode'),customValue=root.querySelector<HTMLInputElement>('#writer-custom-spacing-value');
      if(customMode&&customValue&&document.activeElement!==customMode&&document.activeElement!==customValue){
        const mode=paragraphStyle.lineHeight!==undefined?'exact':paragraphStyle.minLineHeight!==undefined?'minimum':'multiple';
        // Never overwrite a staged mode/value when the user has deliberately selected it.
        if(!customMode.dataset.pending){customMode.value=mode;customValue.value=String(mode==='exact'?paragraphStyle.lineHeight!/EMU_PER_POINT:mode==='minimum'?paragraphStyle.minLineHeight!/EMU_PER_POINT:(paragraphStyle.lineMultiple??240)/240);}
      }
      for(const [id,key]of [['writer-keep-next','keepNext'],['writer-keep-lines','keepLines'],['writer-widow-control','widowControl'],['writer-page-break-before','pageBreakBefore']] as const){
        const control=root.querySelector<HTMLInputElement>('#'+id);
        if(control){
          control.checked=key==='widowControl'?paragraphStyle[key]!==false:!!paragraphStyle[key];
          control.disabled=control.disabled||!!tableContext||!!selection?.cross;
        }
      }
    }
    const listType=root.querySelector<HTMLSelectElement>('#writer-list-type'),listLevel=root.querySelector<HTMLSelectElement>('#writer-list-level'),restart=root.querySelector<HTMLButtonElement>('#writer-list-restart');
    const model=modelOf(host.snapshot()),ref=p?writerEffectiveStyle(model,p).writerList:undefined,level=ref?.numId?model.numbering?.lists[String(ref.numId)]?.levels[ref.level]:undefined;
    if(listType&&document.activeElement!==listType)listType.value=level?.format??'none';
    if(listLevel&&document.activeElement!==listLevel)listLevel.value=String(ref?.level??0);
    if(restart)restart.disabled=!!host.legacyWriter||!selection||host.composing()||level?.format!=='decimal';

    for(const field of metricFields){field.disabled=!selection||host.composing()||!!host.legacyWriter&&field.dataset.modernOnly==='true';const key=field.dataset.metric as 'indent'|'rightIndent'|'firstLineIndent'|'spaceBefore'|'spaceAfter'|'lineHeight';if(document.activeElement!==field)field.value=String((p?writerEffectiveStyle(model,p)[key]??0:0)/EMU_PER_POINT);}
    // The first selected run supplies the displayed value; mixed selections are
    // not represented as uniform. A field change applies only that one property.
    if(style){
      const family=root.querySelector<HTMLInputElement>('#writer-font-family');
      const size=root.querySelector<HTMLInputElement>('#writer-font-size');
      const color=root.querySelector<HTMLInputElement>('#writer-text-color');
      for(const [id,key]of [['writer-character-spacing','characterSpacing'],['writer-kerning-threshold','kerningThreshold']] as const){const f=root.querySelector<HTMLInputElement>('#'+id);if(f&&document.activeElement!==f)f.value=String((style[key]??0)/EMU_PER_POINT);}
      const contextual=root.querySelector<HTMLInputElement>('#writer-contextual-spacing');if(contextual)contextual.checked=!!style.contextualSpacing;
      const rule=root.querySelector<HTMLInputElement>('#writer-bottom-rule');if(rule)rule.checked=!!style.paragraphBottomBorder;
      const ruleColor=root.querySelector<HTMLInputElement>('#writer-rule-color'),ruleWidth=root.querySelector<HTMLInputElement>('#writer-rule-width'),ruleSpace=root.querySelector<HTMLInputElement>('#writer-rule-space'),border=style.paragraphBottomBorder;
      if(ruleColor&&document.activeElement!==ruleColor){const c=border?.color;ruleColor.value=c?.kind==='rgba'?'#'+[c.red,c.green,c.blue].map(n=>n.toString(16).padStart(2,'0')).join(''):'#4f81bd';}
      if(ruleWidth&&document.activeElement!==ruleWidth)ruleWidth.value=String(border?Math.round(border.width*8/EMU_PER_POINT)/8:1);
      if(ruleSpace&&document.activeElement!==ruleSpace)ruleSpace.value=String((border?.space??50800)/EMU_PER_POINT);
      if(family&&document.activeElement!==family)family.value=style.fontFamily??'sans-serif';
      if(size&&document.activeElement!==size)size.value=String((style.fontSize??152400)/EMU_PER_POINT);
      if(color&&document.activeElement!==color){
        const c=style.color;color.value=c?.kind==='rgba'?'#'+[c.red,c.green,c.blue].map(n=>n.toString(16).padStart(2,'0')).join(''):'#20242c';
      }
      const named=root.querySelector<HTMLSelectElement>('#writer-paragraph-style');
      if(named&&document.activeElement!==named)named.value=uniformParagraphStyle()??'';
      const lang=root.querySelector<HTMLInputElement>('#writer-text-language');if(lang&&document.activeElement!==lang)lang.value=style.language??'';
      const dir=root.querySelector<HTMLSelectElement>('#writer-paragraph-direction');if(dir&&document.activeElement!==dir)dir.value=style.paragraphDirection??'';
      const character=root.querySelector<HTMLSelectElement>('#writer-character-style');
      if(character&&document.activeElement!==character){
        const sel=currentSelection();let offset=0,current='';
        if(sel&&p)for(const r of p.runs){const end=offset+inlineText(r).length;if(r.type==='text'&&(sel.start<end||sel.start===end&&sel.start===sel.end)){current=r.styleId??'';break;}offset=end;}
        character.value=current;
      }
    }
    for(const key of ['bold','italic','underline','writerStrike'] as const){
      const b=root.querySelector<HTMLButtonElement>(key==='writerStrike'?'#writer-strike':'#writer-'+key);if(b)b.setAttribute('aria-pressed',String(selectedStyle(key)));
    }
    for(const mode of ['superscript','subscript'] as const)root.querySelector<HTMLButtonElement>('#writer-'+mode)?.setAttribute('aria-pressed',String(selectedProperty('writerVerticalAlign',mode)));
    const underlineChoice=root.querySelector<HTMLSelectElement>('#writer-underline-style');
    if(underlineChoice&&document.activeElement!==underlineChoice){underlineChoice.value=selectedProperty('underline',true)?(['double','dotted','dash','wave'] as const).find(v=>selectedProperty('writerUnderlineStyle',v))??(selectedProperty('writerUnderlineStyle',undefined)?'single':''):(selectedProperty('underline',false)||selectedProperty('underline',undefined))?'none':'';}
    const spacing=root.querySelector<HTMLSelectElement>('#writer-line-spacing');
    if(spacing&&document.activeElement!==spacing&&p){
      const para=writerEffectiveStyle(model,p),value=para.lineHeight!==undefined||para.minLineHeight!==undefined?'custom':String(para.lineMultiple??240);
      spacing.value=Array.from(spacing.options).some(o=>o.value===value)?value:'custom';
    }
    if(styleGalleryButton&&styleGalleryPreview){
      styleGalleryButton.disabled=!selection||host.composing()||!!host.legacyWriter;
      const current=uniformParagraphStyle(),named=current?modelOf(host.snapshot()).styles[current]:undefined;
      styleGalleryPreview.textContent=named?.name??t('writerChooseStyle');
      previewNamedStyle(styleGalleryPreview,current);
    }
    wordStatus.textContent=t('writerWordCountStatus',{count:host.number(statistics().words)});
  }
  function uniformParagraphStyle():string|undefined{
    const range=editingRange();if(!range)return undefined;
    try{
      const model=modelOf(host.snapshot()),segments=resolveWriterRange(host.snapshot(),range).segments;
      const ids=new Set(segments.map(s=>s.paragraph.styleId??model.defaultParagraphStyleId??''));
      return ids.size===1?[...ids][0]:undefined;
    }catch{return undefined;} // Undo may invalidate offsets before native refresh normalizes them.
  }
  function previewNamedStyle(element:HTMLElement,id?:string):void{
    const model=modelOf(host.snapshot()),style=id?resolveTextStyle(model.defaultTextStyle,model.styles,[id],{}).style:model.defaultTextStyle;
    // A compact preview never changes source formatting or loads fonts remotely.
    element.style.fontFamily=style.fontFamily??'sans-serif';element.style.fontSize=Math.min(23,Math.max(12,(style.fontSize??152400)/EMU_PER_CSS_PIXEL))+'px';
    element.style.fontWeight=style.bold?'700':'400';element.style.fontStyle=style.italic?'italic':'normal';
    element.style.textDecorationLine=style.underline?'underline':'none';
  }
  function openStyleGallery():void{
    const selectionRange=editingRange();if(!selectionRange||host.legacyWriter||host.composing()||root.querySelector('dialog[open]'))return;
    const savedRange:WriterRange=selectionRange;
    const snapshot=host.snapshot(),revision=snapshot.revision,current=uniformParagraphStyle();
    const styles=Object.values(modelOf(snapshot).styles).filter(style=>style.kind==='paragraph');
    const dialog=node('dialog','','writer-style-gallery-dialog');dialog.id='writer-style-gallery-dialog';dialog.setAttribute('aria-labelledby','writer-style-gallery-title');
    const title=node('h2',t('ribbonStyles'));title.id='writer-style-gallery-title';
    const search=node('input');search.id='writer-style-gallery-search';search.type='search';search.autocomplete='off';search.setAttribute('aria-label',t('writerChooseStyle'));search.placeholder=t('writerChooseStyle');
    const grid=node('div','','writer-style-gallery-grid');grid.setAttribute('role','group');grid.setAttribute('aria-label',t('writerParagraphStyle'));
    const reset=node('input');reset.type='checkbox';reset.id='writer-style-gallery-reset';reset.checked=resetStyle.checked;
    const resetLabel=node('label','','writer-style-gallery-reset');resetLabel.append(reset,node('span',t('writerApplyStyleReset')));
    const status=node('span','','writer-style-gallery-count');status.setAttribute('role','status');
    let page=0,applied=false;const size=24;
    const previous=button(t('cellPrevPage'),()=>{page--;paintGallery();},'writer-style-gallery-previous');
    const next=button(t('cellNextPage'),()=>{page++;paintGallery();},'writer-style-gallery-next');
    function paintGallery():void{
      const query=search.value.normalize('NFKC').trim().toLowerCase();
      const matches=styles.filter(style=>style.name.normalize('NFKC').toLowerCase().includes(query));
      page=Math.max(0,Math.min(page,Math.max(0,Math.ceil(matches.length/size)-1)));grid.replaceChildren();
      for(const style of matches.slice(page*size,(page+1)*size)){
        const b=button('',()=>safe(()=>{
          if(!host.isCurrent()||!root.isConnected||host.composing()||host.snapshot().revision!==revision)throw new OfficeError('conflict','Document changed while choosing the style');
          if(host.execute(applyWriterParagraphStyle(host.snapshot(),savedRange,style.id,reset.checked))){applied=true;resetStyle.checked=reset.checked;dialog.close();restoreRange(savedRange);syncControls();}
        }));
        b.className='writer-style-gallery-item';b.dataset.styleId=style.id;b.setAttribute('aria-label',style.name);b.setAttribute('aria-pressed',String(style.id===current));
        const preview=node('span',style.name,'writer-style-gallery-preview'),name=node('small',style.name);previewNamedStyle(preview,style.id);b.append(preview,name);grid.append(b);
      }
      status.textContent=t('documentFindMatches',{count:host.number(matches.length)});
      previous.disabled=page===0;next.disabled=(page+1)*size>=matches.length;
    }
    search.oninput=()=>{page=0;paintGallery();};
    search.onkeydown=e=>{if(!e.isComposing&&e.key==='ArrowDown'){e.preventDefault();grid.querySelector<HTMLButtonElement>('button')?.focus();}};
    grid.onkeydown=e=>{
      if(e.isComposing||!['ArrowLeft','ArrowRight','ArrowUp','ArrowDown','Home','End'].includes(e.key))return;
      const items=Array.from(grid.querySelectorAll<HTMLButtonElement>('button')),index=items.indexOf(document.activeElement as HTMLButtonElement);if(index<0)return;
      const columns=Math.max(1,getComputedStyle(grid).gridTemplateColumns.split(' ').length),rtl=getComputedStyle(grid).direction==='rtl';
      const step=e.key==='ArrowDown'?columns:e.key==='ArrowUp'?-columns:(e.key==='ArrowRight'?1:-1)*(rtl?-1:1);
      const target=e.key==='Home'?0:e.key==='End'?items.length-1:Math.min(items.length-1,Math.max(0,index+step));
      e.preventDefault();items[target]?.focus();
    };
    const create=button(t('writerCreateStyle'),()=>{applied=true;dialog.close();root.querySelector<HTMLButtonElement>('#writer-create-style')?.click();},'writer-style-gallery-create');
    const footer=node('div','','writer-style-gallery-footer');footer.append(status,previous,next,create,button(t('close'),()=>dialog.close(),'writer-style-gallery-close'));
    dialog.addEventListener('keydown',event=>{if(event.key==='Escape'&&!event.isComposing){event.preventDefault();event.stopPropagation();dialog.close();}});
    dialog.addEventListener('close',()=>{dialog.remove();if(!applied&&root.isConnected&&host.isCurrent()&&host.snapshot().revision===revision)restoreRange(savedRange);},{once:true});
    dialog.append(title,search,grid,resetLabel,footer);root.append(dialog);paintGallery();dialog.showModal();search.focus();
  }
  function applyDirectStyle(style:TextStyle):void{
    const sel=currentSelection();if(!sel||host.composing())return;
    const range=selectedTextRange();if(!range){if(pageMode)native?.setTypingStyle(style);return;}
    if(host.execute(formatWriterRange(host.snapshot(),range,style,crypto.randomUUID())))restoreRange(range);
  }
  const hasCopiedFormat=()=>state.copiedTextFormat?.documentId===host.snapshot().document.documentId&&state.copiedTextFormat?.legacy===!!host.legacyWriter;
  function copyTextFormat():void{
    const range=selectedTextRange();if(!range||host.composing())return;
    const snapshot=host.snapshot();
    state.copiedTextFormat={documentId:snapshot.document.documentId,legacy:!!host.legacyWriter,style:copyWriterTextFormat(snapshot,range,!!host.legacyWriter)};
    syncControls();
  }
  function pasteTextFormat():void{
    if(!hasCopiedFormat()||!selectedTextRange()||host.composing())return;
    applyDirectStyle(state.copiedTextFormat!.style);
  }
  function cancelBrush():boolean{if(!state.formatBrush)return false;state.formatBrush=undefined;syncControls();return true;}
  function startBrush():void{
    if(cancelBrush())return;
    const range=selectedTextRange();if(!pageMode||!range||host.composing())return;
    const snapshot=host.snapshot();state.formatBrush={revision:snapshot.revision,style:copyWriterTextFormat(snapshot,range,!!host.legacyWriter)};syncControls();
  }
  function applyBrush(range:WriterRange):void{
    const brush=state.formatBrush;if(!brush)return;
    cancelBrush();if(brush.revision!==host.snapshot().revision||host.composing())return;
    safe(()=>{if(host.execute(formatWriterRange(host.snapshot(),range,brush.style,crypto.randomUUID())))restoreRange(range);});
  }
  tool('writerFormatBrush','writer-format-brush',startBrush,true,()=>!!pageMode);
  tool('writerCopyFormat','writer-copy-format',copyTextFormat,true);
  tool('writerPasteFormat','writer-paste-format',pasteTextFormat,true,hasCopiedFormat);
  function format(key:'bold'|'italic'|'underline'|'writerStrike'):void{applyDirectStyle({[key]:!selectedStyle(key)});}
  function script(mode:'superscript'|'subscript'):void{if(!host.legacyWriter)applyDirectStyle({writerVerticalAlign:selectedProperty('writerVerticalAlign',mode)?'baseline':mode});}
  const properties=node('div','','writer-format-fields');
  function field<K extends HTMLInputElement|HTMLSelectElement>(key:MessageKey,element:K,range=true):K{
    const label=node('label','','writer-format-field');label.append(node('span',t(key)),element);element.setAttribute('aria-label',t(key));
    properties.append(label);formatFields.push({element,range});return element;
  }
  const family=field('writerFontFamily',node('input'));family.id='writer-font-family';family.type='text';family.maxLength=512;family.autocomplete='off';
  const fontList=node('datalist');fontList.id='writer-font-options';
  for(const face of ['sans-serif','serif','monospace','Arial','Calibri','Aptos','Times New Roman','Helvetica','Noto Sans','Noto Serif','Microsoft YaHei','SimSun','PingFang SC','Hiragino Sans','Malgun Gothic']){
    const option=node('option');option.value=face;fontList.append(option);
  }
  family.setAttribute('list',fontList.id);properties.append(fontList);
  family.onchange=()=>safe(()=>{const value=family.value.trim();if(!value||/[\x00-\x1f\x7f]/.test(value))throw new OfficeError('invalid','Invalid font family');applyDirectStyle({fontFamily:value});});
  const size=field('writerFontSize',node('input'));size.id='writer-font-size';size.type='number';size.min='1';size.max='1638';size.step='0.5';
  size.onchange=()=>safe(()=>{const n=size.valueAsNumber;if(!Number.isFinite(n)||n<1||n>1638||!Number.isInteger(n*2))throw new OfficeError('invalid','Font size must use half-point increments');applyDirectStyle({fontSize:n*EMU_PER_POINT});});
  for(const [key,label,minimum,maximum,step,fieldId]of [['characterSpacing','writerCharacterSpacing',-1584,1584,.05,'writer-character-spacing'],['kerningThreshold','writerKerningThreshold',0,1638,.5,'writer-kerning-threshold']] as const){
    const input=field(label,node('input'));input.id=fieldId;input.type='number';input.min=String(minimum);input.max=String(maximum);input.step=String(step);input.dataset.modernOnly='true';
    input.onchange=()=>safe(()=>{const v=input.valueAsNumber;if(!Number.isFinite(v)||v<minimum||v>maximum||Math.abs(v/step-Math.round(v/step))>1e-6)throw new OfficeError('invalid','Invalid character spacing or kerning threshold');applyDirectStyle({[key]:Math.round(v*EMU_PER_POINT)});});
  }
  const color=field('writerTextColor',node('input'));color.id='writer-text-color';color.type='color';
  color.onchange=()=>safe(()=>{const v=color.value;if(!/^#[a-f0-9]{6}$/i.test(v))throw new OfficeError('invalid','Invalid text color');applyDirectStyle({color:{kind:'rgba',red:parseInt(v.slice(1,3),16),green:parseInt(v.slice(3,5),16),blue:parseInt(v.slice(5,7),16),alpha:255}});});
  const shade=field('writerShading',node('input'));shade.id='writer-shading';shade.type='color';shade.value='#fff2a8';shade.dataset.modernOnly='true';
  shade.onchange=()=>safe(()=>{const v=shade.value;applyDirectStyle({writerShading:{kind:'rgba',red:parseInt(v.slice(1,3),16),green:parseInt(v.slice(3,5),16),blue:parseInt(v.slice(5,7),16),alpha:255}});});
  const caseChoice=field('writerChangeCase',node('select'));caseChoice.id='writer-change-case';
  const blankCase=node('option','Aa');blankCase.value='';caseChoice.append(blankCase);
  for(const [value,key]of [['sentence','writerSentenceCase'],['lower','writerLowerCase'],['upper','writerUpperCase'],['title','writerTitleCase'],['toggle','writerToggleCase']] as const){const option=node('option',t(key));option.value=value;caseChoice.append(option);}
  caseChoice.onchange=()=>safe(()=>{const mode=caseChoice.value as WriterCaseMode;caseChoice.value='';if(mode)applyCase(mode);});
  const underlineChoice=field('writerUnderline',node('select'));underlineChoice.id='writer-underline-style';underlineChoice.dataset.modernOnly='true';
  for(const [value,key] of [['','writerChooseStyle'],['none','writerUnderlineNone'],['single','writerUnderlineSingle'],['double','writerUnderlineDouble'],['dotted','writerUnderlineDotted'],['dash','writerUnderlineDash'],['wave','writerUnderlineWave']] as const){const option=node('option',t(key));option.value=value;if(!value)option.disabled=true;underlineChoice.append(option);}
  underlineChoice.onchange=()=>safe(()=>{const value=underlineChoice.value;if(!value)return;applyDirectStyle(value==='none'?{underline:false}:value==='single'?{underline:true}:{underline:true,writerUnderlineStyle:value as NonNullable<TextStyle['writerUnderlineStyle']>});});
  const spacingChoice=field('writerLineSpacing',node('select'),false);spacingChoice.id='writer-line-spacing';
  for(const n of [240,276,360,480,600,720]){const option=node('option',host.number(n/240));option.value=String(n);spacingChoice.append(option);}
  const customSpacing=node('option',t('writerCustomSpacing'));customSpacing.value='custom';customSpacing.disabled=true;spacingChoice.append(customSpacing);
  spacingChoice.onchange=()=>safe(()=>{const n=Number(spacingChoice.value);if(Number.isSafeInteger(n)&&n>0)applyParagraphFormat({lineMultiple:n});});
  const highlight=field('writerHighlight',node('select'));highlight.id='writer-highlight';highlight.dataset.modernOnly='true';
  const highlightPlaceholder=node('option','—');highlightPlaceholder.value='';highlight.append(highlightPlaceholder);
  for(const [value,hex] of Object.entries(WRITER_HIGHLIGHTS)){
    const option=node('option',hex?('■ '+hex.toUpperCase()):t('writerNoHighlight'));option.value=value;if(hex){const c=hex.slice(1);const luminance=299*parseInt(c.slice(0,2),16)+587*parseInt(c.slice(2,4),16)+114*parseInt(c.slice(4,6),16);option.style.backgroundColor=hex;option.style.color=luminance>=128000?'#111111':'#ffffff';}highlight.append(option);
  }
  highlight.onchange=()=>safe(()=>{if(highlight.value){applyDirectStyle({writerHighlight:highlight.value as TextStyle['writerHighlight']});highlight.value='';}});
  const headingLevel=field('writerOutline',node('select'),false);headingLevel.id='writer-heading-level';headingLevel.dataset.modernOnly='true';
  for(let level=0;level<=9;level++){const option=node('option',level===9?t('writerBodyLevel'):t('writerHeading',{level:host.number(level+1)}));option.value=String(level);headingLevel.append(option);}
  headingLevel.onchange=()=>safe(()=>{const range=editingRange();if(range&&!host.legacyWriter&&!host.composing()&&host.execute(setWriterOutlineLevel(host.snapshot(),range,Number(headingLevel.value))))restoreRange(range);});
  const resetStyle=node('input');resetStyle.type='checkbox';resetStyle.id='writer-style-reset';resetStyle.dataset.modernOnly='true';
  const lang=field('writerTextLanguage',node('input'));lang.id='writer-text-language';lang.type='text';lang.maxLength=128;lang.placeholder='en-US';
  lang.onchange=()=>safe(()=>{const value=lang.value.trim();if(!value)throw new OfficeError('invalid','Document language tag is required');applyDirectStyle({language:value});});
  const dir=field('writerParagraphDirection',node('select'),false);dir.id='writer-paragraph-direction';
  for(const [value,key] of [['','writerChooseStyle'],['ltr','writerLtr'],['rtl','writerRtl']] as const){const item=node('option',t(key));item.value=value;if(!value)item.disabled=true;dir.append(item);}
  dir.onchange=()=>safe(()=>{const sel=currentSelection();if(sel&&!host.composing()&&(dir.value==='ltr'||dir.value==='rtl')&&host.execute(setParagraphDirection(host.snapshot(),sel.id,dir.value))){state.focus=true;host.render();}});
  const doc=modelOf(host.snapshot());
  for(const kind of ['paragraph','character'] as const){
    const list=Object.values(doc.styles).filter(s=>s.kind===kind);
    if(host.legacyWriter)continue;
    const selectStyle=field(kind==='paragraph'?'writerParagraphStyle':'writerCharacterStyle',node('select'),kind==='character');selectStyle.id='writer-'+kind+'-style';
    const blank=node('option',t('writerChooseStyle'));blank.value='';blank.disabled=true;selectStyle.append(blank);
    for(const style of list){const item=node('option',style.name);item.value=style.id;selectStyle.append(item);}
    selectStyle.onchange=()=>safe(()=>{
      const sel=currentSelection();if(!sel||!selectStyle.value||host.composing()||kind==='character'&&sel.cross)return;
      const range=editingRange();if(!range)return;
      const command=kind==='paragraph'?applyWriterParagraphStyle(host.snapshot(),range,selectStyle.value,resetStyle.checked):setCharacterNamedStyle(host.snapshot(),sel.id,sel.start,sel.end,selectStyle.value,crypto.randomUUID());
      if(host.execute(command))restoreRange(range);
    });
  }
  if(!host.legacyWriter){
    const label=node('label','','writer-format-field');label.append(node('span',t('writerApplyStyleReset')),resetStyle);resetStyle.setAttribute('aria-label',t('writerApplyStyleReset'));properties.append(label);formatFields.push({element:resetStyle,range:false});
  }
  const styleGallery=node('div','','writer-style-launch');
  if(!host.legacyWriter){
    styleGalleryButton=button('',()=>safe(openStyleGallery),'writer-style-gallery');styleGalleryButton.onmousedown=e=>e.preventDefault();
    styleGalleryButton.setAttribute('aria-label',t('writerChooseStyle'));styleGalleryButton.title=t('writerChooseStyle');
    styleGalleryPreview=node('span',t('writerChooseStyle'),'writer-style-gallery-preview');styleGalleryButton.append(styleGalleryPreview,node('small',t('ribbonStyles')));styleGallery.append(styleGalleryButton);properties.append(styleGallery);
  }
  root.insertBefore(properties,note);
  for(const [key,label] of [['bold','writerBold'],['italic','writerItalic'],['underline','writerUnderline']] as const)tool(label,'writer-'+key,()=>format(key),true);
  tool('writerCreateStyle','writer-create-style',()=>{
    const range=editingRange();if(!range||host.legacyWriter||host.composing()||root.querySelector('dialog[open]'))return;
    const revision=host.snapshot().revision,dialog=node('dialog');dialog.id='writer-create-style-dialog';
    const heading=node('h3',t('writerCreateStyle')),note=node('p',t('writerCreateStyleNote'),'muted');
    const name=node('input');name.id='writer-new-style-name';name.maxLength=128;name.required=true;name.type='text';name.setAttribute('aria-label',t('writerStyleName'));
    const nameLabel=node('label','','writer-format-field');nameLabel.append(node('span',t('writerStyleName')),name);
    const kind=node('select');kind.id='writer-new-style-kind';kind.setAttribute('aria-label',t('writerChooseStyle'));
    for(const [value,label]of [['paragraph','writerParagraphStyle'],['character','writerCharacterStyle']] as const){const item=node('option',t(label));item.value=value;kind.append(item);}
    const cancel=button(t('cancel'),()=>dialog.close(),'writer-create-style-cancel');
    const apply=button(t('writerCreateStyle'),()=>safe(()=>{
      if(!host.isCurrent()||host.snapshot().revision!==revision||host.composing())throw new OfficeError('conflict','Document changed while creating the style');
      if(!name.value.trim())throw new OfficeError('invalid','Style name is required');
      const command=createWriterStyleFromSelection(host.snapshot(),range,'OexStyle-'+crypto.randomUUID(),name.value,kind.value as 'paragraph'|'character');
      if(host.execute(command)){dialog.close();state.pageRange=range;state.focus=true;host.render();}
    }),'writer-create-style-apply');
    dialog.append(heading,note,nameLabel,kind,cancel,apply);dialog.addEventListener('close',()=>dialog.remove(),{once:true});root.append(dialog);dialog.showModal();name.focus();
  },false,()=>!host.legacyWriter);
  tool('writerManageStyles','writer-manage-styles',()=>{
    const range=editingRange();if(!range||host.legacyWriter||host.composing()||root.querySelector('dialog[open]'))return;
    const revision=host.snapshot().revision,dialog=node('dialog');dialog.id='writer-manage-styles-dialog';
    const heading=node('h3',t('writerManageStyles')),note=node('p',t('writerManageStylesNote'),'muted');
    const choice=node('select');choice.id='writer-manage-style-choice';choice.setAttribute('aria-label',t('writerChooseStyle'));
    const editable=Object.values(modelOf(host.snapshot()).styles).filter(s=>s.writerCustom&&s.id!==modelOf(host.snapshot()).defaultParagraphStyleId&&!Object.values(modelOf(host.snapshot()).styles).some(p=>p.basedOn===s.id));
    if(!editable.length)return;
    for(const style of editable){const option=node('option',style.name);option.value=style.id;choice.append(option);}
    const name=node('input');name.type='text';name.maxLength=128;name.id='writer-manage-style-name';name.setAttribute('aria-label',t('writerStyleName'));
    const label=node('label','','writer-format-field');label.append(node('span',t('writerStyleName')),name);
    function apply(command:()=>DocumentCommand){safe(()=>{
      if(!host.isCurrent()||host.snapshot().revision!==revision||host.composing())throw new OfficeError('conflict','Document changed while managing the style');
      if(host.execute(command())){dialog.close();state.pageRange=range;state.focus=true;host.render();}
    });}
    const rename=button(t('writerRenameStyle'),()=>apply(()=>renameWriterCustomStyle(host.snapshot(),choice.value,name.value)),'writer-rename-style');
    const update=button(t('writerUpdateStyle'),()=>apply(()=>updateWriterCustomStyle(host.snapshot(),range,choice.value)),'writer-update-style');
    const remove=button(t('writerDeleteUnusedStyle'),()=>apply(()=>deleteWriterCustomStyle(host.snapshot(),choice.value)),'writer-delete-style');
    const sync=()=>{name.value=editable.find(s=>s.id===choice.value)?.name??'';remove.disabled=writerCustomStyleUsed(host.snapshot(),choice.value);};
    choice.onchange=sync;sync();dialog.append(heading,note,choice,label,rename,update,remove,button(t('close'),()=>dialog.close(),'writer-manage-styles-close'));
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});root.append(dialog);dialog.showModal();name.focus();
  },false,()=>!host.legacyWriter&&Object.values(modelOf(host.snapshot()).styles).some(s=>s.writerCustom&&s.id!==modelOf(host.snapshot()).defaultParagraphStyleId&&!Object.values(modelOf(host.snapshot()).styles).some(p=>p.basedOn===s.id)));
  tool('writerFontGrow','writer-font-grow',()=>stepSize('grow'),true);
  tool('writerFontShrink','writer-font-shrink',()=>stepSize('shrink'),true);
  tool('writerStrike','writer-strike',()=>format('writerStrike'),true,()=>!host.legacyWriter);
  tool('writerSuperscript','writer-superscript',()=>script('superscript'),true,()=>!host.legacyWriter);
  tool('writerSubscript','writer-subscript',()=>script('subscript'),true,()=>!host.legacyWriter);
  tool('writerShading','writer-shading-apply',()=>applyDirectStyle({writerShading:{kind:'rgba',red:parseInt(shade.value.slice(1,3),16),green:parseInt(shade.value.slice(3,5),16),blue:parseInt(shade.value.slice(5,7),16),alpha:255}}),true,()=>!host.legacyWriter);
  tool('writerNoShading','writer-shading-clear',()=>applyDirectStyle({writerShading:null}),true,()=>!host.legacyWriter);
  tool('writerClearCharacter','writer-clear-character',clearCharacter,true);
  for(const [alignment,label] of [['start','writerAlignLeft'],['center','writerAlignCenter'],['end','writerAlignRight'],['justify','writerAlignJustify']] as const)
    tool(label,'writer-align-'+alignment,()=>applyParagraphFormat({alignment}));
  function split():void{
    const sel=currentSelection();if(!sel||host.composing()||sel.cross)return;
    const newId=crypto.randomUUID(),prefix=crypto.randomUUID();
    if(host.execute(splitParagraphRange(host.snapshot(),sel.id,sel.start,sel.end,prefix,newId))){
      state.paragraphId=newId;state.start=0;state.end=0;state.focus=true;host.render();
    }
  }
  tool('writerSplit','writer-split',split);
  function pageBreakAtSelection():void{
    const range=editingRange();if(!range||host.composing()||contextTable())return;
    const plan=insertWriterPageBreak(host.snapshot(),range,crypto.randomUUID());
    if(host.execute(plan.command))restoreRange({anchor:plan.caret,focus:plan.caret},true);
  }
  tool('writerPageBreakAtCaret','writer-page-break',pageBreakAtSelection,false,()=>!contextTable());
  const tableBar=node('div','','writer-table-controls');
  tableBar.setAttribute('role','toolbar');tableBar.setAttribute('aria-label',t('writerTable'));
  function tableField(key:MessageKey,id:string,value:string,min:number,max:number,step:string):HTMLInputElement{
    const label=node('label','','writer-format-field'),input=node('input');input.id=id;input.type='number';input.min=String(min);input.max=String(max);input.step=step;input.value=value;input.setAttribute('aria-label',t(key));
    label.append(node('span',t(key)),input);tableBar.append(label);tableInputs.push(input);return input;
  }
  const rowsField=tableField('writerTableRows','writer-table-rows','2',1,50,'1');
  const colsField=tableField('writerTableColumns','writer-table-columns','2',1,16,'1');
  function focusTable(tableId:string,row=0,column=0):void{
    const table=modelOf(host.snapshot()).sections.flatMap(s=>s.blocks).find(b=>b.id===tableId);
    if(table?.type!=='table')return;
    const slot=table.rows[Math.min(row,table.rows.length-1)]!.cells[Math.min(column,table.columnWidths.length-1)]!;
    const cell=slot.coveredBy?table.rows.flatMap(r=>r.cells).find(c=>c.id===slot.coveredBy):slot;
    const paragraph=cell?.blocks.find(b=>b.type==='paragraph');
    if(paragraph){state.paragraphId=paragraph.id;state.start=0;state.end=0;state.focus=true;}
  }
  function changeTable(make:(c:NonNullable<ReturnType<typeof contextTable>>)=>DocumentCommand,rowDelta=0,colDelta=0):void{
    const c=contextTable();if(!c||host.composing())return;
    if(host.execute(make(c))){focusTable(c.tableId,c.row+rowDelta,c.column+colDelta);host.render();}
  }
  tool('writerInsertTable','writer-insert-table',()=>{
    const sel=currentSelection();if(!sel||host.composing()||contextTable())return;
    const prefix=crypto.randomUUID();
    if(host.execute(insertTableAfter(host.snapshot(),sel.id,rowsField.valueAsNumber,colsField.valueAsNumber,prefix))){
      focusTable(prefix+'-1');host.render();
    }
  },false,()=>!contextTable(),tableBar);
  function unmergedTable(){const c=contextTable();return c&&!hasMergedTableCells(c.table)?c:undefined;}
  tool('writerInsertRowAbove','writer-table-row-above',()=>changeTable(c=>insertTableRow(host.snapshot(),c.tableId,c.row,crypto.randomUUID())),false,()=>!!unmergedTable(),tableBar);
  tool('writerInsertColumnLeft','writer-table-column-left',()=>changeTable(c=>insertTableColumn(host.snapshot(),c.tableId,c.column,crypto.randomUUID())),false,()=>!!unmergedTable(),tableBar);
  tool('writerAddRow','writer-table-add-row',()=>changeTable(c=>insertTableRow(host.snapshot(),c.tableId,c.row+1,crypto.randomUUID()),1),false,()=>!!unmergedTable(),tableBar);
  tool('writerDeleteRow','writer-table-delete-row',()=>changeTable(c=>deleteTableRow(host.snapshot(),c.tableId,c.row)),false,()=>!!unmergedTable()&&unmergedTable()!.table.rows.length>1,tableBar);
  tool('writerAddColumn','writer-table-add-column',()=>changeTable(c=>insertTableColumn(host.snapshot(),c.tableId,c.column+1,crypto.randomUUID()),0,1),false,()=>!!unmergedTable(),tableBar);
  tool('writerDeleteColumn','writer-table-delete-column',()=>changeTable(c=>deleteTableColumn(host.snapshot(),c.tableId,c.column)),false,()=>!!unmergedTable()&&unmergedTable()!.table.columnWidths.length>1,tableBar);
  // The current cell is the top-left of a merge rectangle. Keep the two
  // dimensions explicit, so no ambiguous cross-cell text selection is needed.
  function mergeAnchor(){
    const c=contextTable();if(!c||host.legacyWriter)return undefined;
    const anchor=c.table.rows[c.row]!.cells[c.column]!;
    return !anchor.merge&&!anchor.coveredBy?c:undefined;
  }
  const mergeRows=tableField('writerTableRows','writer-table-merge-rows','1',1,500,'1');
  const mergeCols=tableField('writerTableColumns','writer-table-merge-columns','2',1,64,'1');
  function canMerge(){
    const c=mergeAnchor(),rows=mergeRows.valueAsNumber,cols=mergeCols.valueAsNumber;
    if(!c||!Number.isInteger(rows)||!Number.isInteger(cols)||rows<1||cols<1||rows*cols<2||c.row+rows>c.table.rows.length||c.column+cols>c.table.columnWidths.length)return false;
    for(let r=c.row;r<c.row+rows;r++)for(let col=c.column;col<c.column+cols;col++){const slot=c.table.rows[r]!.cells[col]!;if(slot.merge||slot.coveredBy)return false;}
    return true;
  }
  mergeRows.oninput=syncControls;mergeCols.oninput=syncControls;
  tool('writerMergeCells','writer-table-merge',()=>changeTable(c=>mergeTableCells(host.snapshot(),c.tableId,c.row,c.column,mergeRows.valueAsNumber,mergeCols.valueAsNumber)),false,canMerge,tableBar);
  tool('writerSplitCell','writer-table-split-cell',()=>changeTable(c=>splitTableCell(host.snapshot(),c.tableId,c.row,c.column,crypto.randomUUID())),false,()=>{
    const c=contextTable();return !host.legacyWriter&&!!c?.table.rows[c.row]!.cells[c.column]!.merge;
  },tableBar);
  const totalWidthField=tableField('writerTableTotalWidth','writer-table-total-width','',12,1584,'0.05');
  totalWidthField.onchange=()=>safe(()=>changeTable(c=>setWriterTableWidth(host.snapshot(),c.tableId,Math.round(totalWidthField.valueAsNumber*20)*EMU_PER_TWIP)));
  tool('writerDistributeColumns','writer-table-distribute',()=>changeTable(c=>distributeWriterTableColumns(host.snapshot(),c.tableId)),false,()=>!!contextTable(),tableBar);
  tool('writerTablePadding','writer-table-padding',()=>safe(()=>{
    const c=contextTable();if(!c||host.legacyWriter)return;
    const dialog=node('dialog','','writer-statistics-dialog');dialog.id='writer-table-padding-dialog';dialog.setAttribute('aria-labelledby','writer-table-padding-title');
    const title=node('h2',t('writerTablePadding'));title.id='writer-table-padding-title';dialog.append(title);
    const initial=c.table.cellPadding??DEFAULT_TABLE_PADDING,inputs={} as Record<keyof typeof DEFAULT_TABLE_PADDING,HTMLInputElement>;
    for(const [key,label] of [['top','writerMarginTop'],['right','writerMarginRight'],['bottom','writerMarginBottom'],['left','writerMarginLeft']] as const){
      const input=node('input');input.type='number';input.min='0';input.max='1584';input.step='.05';input.value=String(initial[key]/EMU_PER_POINT);input.id='writer-padding-'+key;input.setAttribute('aria-label',t(label));inputs[key]=input;
      const row=node('label','','writer-format-field');row.append(node('span',t(label)),input);dialog.append(row);
    }
    const close=button(t('cancel'),()=>dialog.close(),'writer-padding-cancel'),apply=button(t('writerApplyPage'),()=>safe(()=>{
      const padding={top:emu(inputs.top),right:emu(inputs.right),bottom:emu(inputs.bottom),left:emu(inputs.left)};
      if(host.execute(setWriterTablePadding(host.snapshot(),c.tableId,padding))){dialog.close();host.render();}
    }),'writer-padding-apply');
    dialog.append(close,apply);dialog.addEventListener('close',()=>dialog.remove(),{once:true});root.append(dialog);dialog.showModal();
  }),false,()=>!!contextTable()&&!host.legacyWriter,tableBar);
  const widthField=tableField('writerColumnWidth','writer-table-width','',12,1584,'0.05');
  widthField.onchange=()=>safe(()=>{const n=widthField.valueAsNumber;if(!Number.isFinite(n)||n<12)throw new OfficeError('invalid','Invalid column width');changeTable(c=>resizeTableColumn(host.snapshot(),c.tableId,c.column,Math.round(n*20)*EMU_PER_TWIP));});
  tool('writerTableBorder','writer-table-border',()=>changeTable(c=>setTableBorder(host.snapshot(),c.tableId,c.table.border?null:{width:6350,color:{kind:'rgba',red:0,green:0,blue:0,alpha:255}})),false,()=>!!contextTable(),tableBar);
  tool('writerDeleteTable','writer-table-delete',()=>{
    const c=contextTable();if(!c||host.composing())return;
    if(host.execute(deleteTable(host.snapshot(),c.tableId))){state.paragraphId=undefined;state.start=0;state.end=0;host.render();}
  },false,()=>!!contextTable(),tableBar);
  root.insertBefore(tableBar,note);
  const pictureBar=node('div','','writer-table-controls');
  let pictureMode:'after'|'inline'='after';
  const imagePicker=node('input');imagePicker.type='file';imagePicker.accept='image/png,image/jpeg,.png,.jpg,.jpeg';imagePicker.id='writer-image-file';imagePicker.hidden=true;
  pictureBar.append(imagePicker);
  tool('writerInsertImage','writer-insert-image',()=>{pictureMode='after';imagePicker.click();},false,undefined,pictureBar);
  tool('writerInsertInlineImage','writer-insert-inline-image',()=>{pictureMode='inline';imagePicker.click();},false,undefined,pictureBar);
  imagePicker.onchange=()=>{const file=imagePicker.files?.[0],sel=currentSelection(),revision=host.snapshot().revision,mode=pictureMode;imagePicker.value='';
    if(!file||!sel||host.composing()||sel.cross)return;
    void(async()=>{
      if(file.size>8*1024*1024)throw new OfficeError('limit','Image exceeds byte budget');
      const resource=await host.prepareImage(new Uint8Array(await file.arrayBuffer()));
      if(!root.isConnected||!host.isCurrent()||host.composing()||host.snapshot().revision!==revision)throw new OfficeError('conflict','Document changed during image selection');
      const id=crypto.randomUUID(),command=mode==='inline'?insertImageAt(host.snapshot(),sel.id,sel.start,sel.end,resource,id):insertImageAfter(host.snapshot(),sel.id,resource,id);
      if(host.execute(command)){if(mode==='inline'){state.start=state.end=sel.start+1;state.focus=true;}host.render();}
    })().catch(host.error);
  };
  if(pageMode){
    const chosenImage=()=>{
      const sel=currentSelection();if(!sel||sel.cross)return undefined;const p=locateParagraph(host.snapshot(),sel.id).paragraph;let offset=0;
      for(const run of p.runs){const end=offset+inlineText(run).length;if(run.type==='image'&&sel.start<=end&&sel.end>=offset)return run.nativeEmbeddedWorkbookId?undefined:run;offset=end;}return undefined;
    };
    const imageWidth=tableField('writerImageWidth','writer-native-image-width','',1,1584,'0.05');
    const imageHeight=tableField('writerImageHeight','writer-native-image-height','',1,1584,'0.05');
    for(const control of [imageWidth,imageHeight]){tableInputs.splice(tableInputs.indexOf(control),1);pictureBar.append(control.closest('label')!);}
    imageHeight.onchange=()=>safe(()=>{const img=chosenImage();if(img&&!host.composing()&&host.execute(resizeInlineImageHeight(host.snapshot(),img.id,Math.round(imageHeight.valueAsNumber*20)*EMU_PER_TWIP)))scheduleLayout();});
    for(const [mode,key]of [['fit','writerFitImage'],['original','writerOriginalImage']] as const)tool(key,'writer-image-'+mode,()=>{const img=chosenImage();if(img&&!host.composing()&&host.execute(fitWriterImage(host.snapshot(),img.id,mode)))scheduleLayout();},false,()=>!!chosenImage(),pictureBar);
    imageWidth.onchange=()=>safe(()=>{const img=chosenImage();if(img&&!host.composing()&&host.execute(resizeInlineImage(host.snapshot(),img.id,Math.round(imageWidth.valueAsNumber*20)*EMU_PER_TWIP)))scheduleLayout();});
    tool('writerImageOwnParagraph','writer-image-own-paragraph',()=>{const img=chosenImage();if(!img||host.composing())return;const plan=moveWriterImageToOwnParagraph(host.snapshot(),img.id,crypto.randomUUID());if(host.execute(plan.command)){const range={anchor:{paragraphId:plan.paragraphId,offset:0},focus:{paragraphId:plan.paragraphId,offset:1}};restoreRange(range,true);}},false,()=>{const img=chosenImage(),sel=currentSelection();if(!img||!sel||contextTable()||host.legacyWriter)return false;const p=locateParagraph(host.snapshot(),sel.id).paragraph,style=writerEffectiveStyle(modelOf(host.snapshot()),p);return p.runs.length>1&&!p.nativeBookmarks&&!p.nativeMissingStyleId&&!style.writerList?.numId&&!style.pageBreakBefore;},pictureBar);
    tool('writerPictureWrap','writer-picture-wrap',()=>{
      const img=chosenImage();if(!img||host.legacyWriter||host.composing()||root.querySelector('dialog[open]'))return;
      const revision=host.snapshot().revision,bounds=writerPictureFloatBounds(host.snapshot(),img.id),dialog=node('dialog');dialog.id='writer-picture-wrap-dialog';
      const heading=node('h3',t('writerPictureWrap')),note=node('p',t('writerPictureWrapNote'),'muted');
      const mode=node('select');mode.id='writer-picture-wrap-mode';mode.setAttribute('aria-label',t('writerPictureWrap'));
      for(const [value,label]of [['inline','writerPictureInline'],['left','writerPictureFloatLeft'],['right','writerPictureFloatRight']] as const){const item=node('option',t(label));item.value=value;mode.append(item);}
      mode.value=img.writerFloat?.side??'inline';
      function metric(key:MessageKey,id:string,initial:number,max:number){const label=node('label','','writer-format-field'),field=node('input');field.id=id;field.type='number';field.min='0';field.max=String(Math.floor(max/635)/20);field.step='.05';field.value=String(Math.round(initial/635)/20);field.setAttribute('aria-label',t(key));label.append(node('span',t(key)),field);return {label,field};}
      const x=metric('writerPictureOffsetX','writer-picture-offset-x',img.writerFloat?.x??0,Math.max(0,bounds.width-img.width));
      const y=metric('writerPictureOffsetY','writer-picture-offset-y',img.writerFloat?.y??0,Math.max(0,bounds.height-img.height-24*EMU_PER_POINT));
      const gap=metric('writerPictureGap','writer-picture-wrap-gap',img.writerFloat?.gap??6*EMU_PER_POINT,72*EMU_PER_POINT);
      function sync(reset=false){const inline=mode.value==='inline';for(const f of [x,y,gap])f.field.disabled=inline;if(reset&&!inline)x.field.value=mode.value==='right'?String(Math.floor(Math.max(0,bounds.width-img!.width)/635)/20):'0';}
      mode.onchange=()=>sync(true);sync();
      const apply=button(t('writerApplyPage'),()=>safe(()=>{
        if(!host.isCurrent()||host.snapshot().revision!==revision||host.composing())throw new OfficeError('conflict','Document changed while positioning the picture');
        if(mode.value!=='inline'&&[x,y,gap].some(f=>!Number.isFinite(f.field.valueAsNumber)||!f.field.checkValidity()))throw new OfficeError('invalid','Invalid picture position');
        const position=mode.value==='inline'?null:{side:mode.value as 'left'|'right',x:Math.round(x.field.valueAsNumber*20)*635,y:Math.round(y.field.valueAsNumber*20)*635,gap:Math.round(gap.field.valueAsNumber*20)*635};
        const plan=setWriterImageFloat(host.snapshot(),img.id,position);
        if(host.execute(plan.command)){dialog.close();restoreRange({anchor:{paragraphId:plan.paragraphId,offset:plan.offset},focus:{paragraphId:plan.paragraphId,offset:plan.offset+1}},true);}
      }),'writer-picture-wrap-apply');
      dialog.append(heading,note,mode,x.label,y.label,gap.label,button(t('cancel'),()=>dialog.close(),'writer-picture-wrap-cancel'),apply);
      dialog.addEventListener('close',()=>dialog.remove(),{once:true});root.append(dialog);dialog.showModal();
    },false,()=>!!chosenImage()&&!host.legacyWriter&&!contextTable(),pictureBar);
    tool('writerRemoveImage','writer-native-image-remove',()=>{const img=chosenImage();if(img&&!host.composing()&&host.execute(removeInlineImage(host.snapshot(),img.id))){state.pageRange=undefined;state.focus=false;host.render();}},false,()=>!!chosenImage(),pictureBar);
    nativeImageSync=()=>{const img=chosenImage();for(const [control,key]of [[imageWidth,'width'],[imageHeight,'height']] as const){control.disabled=!img||host.composing();if(document.activeElement!==control)control.value=img?String(Math.round(img[key]/EMU_PER_TWIP)/20):'';}};
  }
  root.insertBefore(pictureBar,note);
  const pageBarControls=node('div','','writer-table-controls');
  const sections=modelOf(host.snapshot()).sections;
  let docSection=sections.find(s=>s.id===state.pageSectionId)??sections[0]!;state.pageSectionId=docSection.id;const pg=docSection.page;
  const sectionChoice=node('select');sectionChoice.id='writer-section';sectionChoice.setAttribute('aria-label',t('writerSection'));
  for(let i=0;i<sections.length;i++){const item=node('option',t('writerSectionNumber',{number:host.number(i+1)}));item.value=sections[i]!.id;sectionChoice.append(item);}sectionChoice.value=docSection.id;pageBarControls.append(sectionChoice);
  function setting(key:MessageKey,id:string,value:number):HTMLInputElement{
    const label=node('label','','writer-format-field'),input=node('input');input.type='number';input.id=id;input.step='0.05';input.min='0';input.max='1584';input.value=String(Math.round(value/EMU_PER_TWIP)/20);input.setAttribute('aria-label',t(key));label.append(node('span',t(key)),input);pageBarControls.append(label);return input;
  }
  const paper= node('select');paper.id='writer-paper';paper.setAttribute('aria-label',t('writerPaper'));
  for(const [value,label] of [['custom','writerCustomPaper'],['a4','writerA4'],['letter','writerLetter'],['a3','writerA3']] as const){const option=node('option',t(label));option.value=value;paper.append(option);}
  const orientation=node('select');orientation.id='writer-orientation';orientation.setAttribute('aria-label',t('writerOrientation'));
  for(const [value,key] of [['portrait','writerPortrait'],['landscape','writerLandscape']] as const){const option=node('option',t(key));option.value=value;orientation.append(option);}orientation.value=pg.width>pg.height?'landscape':'portrait';
  pageBarControls.append(paper,orientation);
  const pw=setting('writerPageWidth','writer-page-width',pg.width),ph=setting('writerPageHeight','writer-page-height',pg.height);
  const top=setting('writerMarginTop','writer-margin-top',pg.margins.top),right=setting('writerMarginRight','writer-margin-right',pg.margins.right),bottom=setting('writerMarginBottom','writer-margin-bottom',pg.margins.bottom),left=setting('writerMarginLeft','writer-margin-left',pg.margins.left);
  const marginPreset=node('select');marginPreset.id='writer-margin-preset';marginPreset.setAttribute('aria-label',t('writerMarginPreset'));
  for(const [value,key]of [['','writerCustomPaper'],['normal','writerMarginNormal'],['narrow','writerMarginNarrow'],['wide','writerMarginWide']] as const){const option=node('option',t(key));option.value=value;marginPreset.append(option);}
  marginPreset.onchange=()=>{const values:Record<string,number[]>={normal:[72,72,72,72],narrow:[36,36,36,36],wide:[72,144,72,144]};const set=values[marginPreset.value];if(set)[top,right,bottom,left].forEach((control,i)=>control.value=String(set[i]));};
  const allSections=node('input');allSections.type='checkbox';allSections.id='writer-all-sections';const allLabel=node('label','','writer-format-field');allLabel.append(node('span',t('writerAllSections')),allSections);allSections.setAttribute('aria-label',t('writerAllSections'));
  pageBarControls.append(marginPreset,allLabel);
  sectionChoice.onchange=()=>{if(host.composing()){sectionChoice.value=docSection.id;return;}docSection=sections.find(s=>s.id===sectionChoice.value)??sections[0]!;state.pageSectionId=docSection.id;const p=docSection.page;
    marginPreset.value='';paper.value='custom';orientation.value=p.width>p.height?'landscape':'portrait';for(const [input,value] of [[pw,p.width],[ph,p.height],[top,p.margins.top],[right,p.margins.right],[bottom,p.margins.bottom],[left,p.margins.left]] as const)input.value=String(Math.round(value/EMU_PER_TWIP)/20);
  };
  tool('writerSectionBreak','writer-section-break',()=>{const sel=currentSelection();if(!sel||host.composing()||contextTable())return;const split=splitWriterSectionAfter(host.snapshot(),sel.id,crypto.randomUUID());if(host.execute(split.command)){state.pageSectionId=split.sectionId;state.paragraphId=split.paragraphId||undefined;state.start=state.end=0;state.focus=true;host.render();}},false,()=>!contextTable(),pageBarControls);
  const presets:Readonly<Record<string,readonly [number,number]>>={a4:[11906,16838],letter:[12240,15840],a3:[16838,23811]};
  paper.onchange=()=>{const pair=presets[paper.value];if(pair){const [w,h]=orientation.value==='landscape'?[pair[1],pair[0]]:pair;pw.value=String(w/20);ph.value=String(h/20);}};
  orientation.onchange=()=>{if((pw.valueAsNumber>ph.valueAsNumber)!==(orientation.value==='landscape')){const v=pw.value;pw.value=ph.value;ph.value=v;}};
  const emu=(input:HTMLInputElement)=>Math.round(input.valueAsNumber*20)*EMU_PER_TWIP;
  const apply=button(t('writerApplyPage'),()=>safe(()=>{
    if(host.composing())return;
    const values={width:emu(pw),height:emu(ph),margins:{top:emu(top),right:emu(right),bottom:emu(bottom),left:emu(left)}};
    const snapshot=host.snapshot(),ids=allSections.checked?modelOf(snapshot).sections.map(s=>s.id):[docSection.id];
    if(host.execute(setWriterPages(snapshot,ids,values)))host.render();
  }),'writer-apply-page');pageBarControls.append(apply);
  const storyDialog=node('dialog');storyDialog.id='writer-story-dialog';storyDialog.setAttribute('aria-labelledby','writer-story-title');
  const storyHead=node('header'),storyTitle=node('h2',t('writerRunningStories'));storyTitle.id='writer-story-title';storyHead.append(storyTitle);
  const closeStory=button(t('close'),()=>storyDialog.close());storyHead.append(closeStory);storyDialog.append(storyHead);
  const storyField=<T extends HTMLInputElement|HTMLSelectElement>(label:MessageKey,input:T):T=>{
    const wrapper=node('label');wrapper.append(node('span',t(label)),input);input.setAttribute('aria-label',t(label));storyDialog.append(wrapper);return input;
  };
  const storySection=storyField('writerSection',node('select'));storySection.id='writer-story-section';
  const storyKind=storyField('writerRunningStories',node('select'));storyKind.id='writer-story-kind';
  for(const [value,key] of [['header','writerHeader'],['footer','writerFooter']] as const){const o=node('option',t(key));o.value=value;storyKind.append(o);}
  const storyVariant=storyField('writerStoryVariant',node('select'));storyVariant.id='writer-story-variant';
  for(const [value,key]of [['default','writerStoryDefaultPage'],['first','writerStoryFirstPage'],['even','writerStoryEvenPage']] as const){const o=node('option',t(key));o.value=value;storyVariant.append(o);}
  const firstPage=storyField('writerDifferentFirstPage',node('input'));firstPage.type='checkbox';firstPage.id='writer-story-first-page';
  const evenOdd=storyField('writerDifferentEvenOdd',node('input'));evenOdd.type='checkbox';evenOdd.id='writer-story-even-odd';
  const paragraphChoice=storyField('ribbonParagraph',node('select'));paragraphChoice.id='writer-story-paragraph';
  const storyText=storyField('ribbonText',node('input'));storyText.id='writer-story-text';storyText.maxLength=4096;
  const pageField=storyField('writerAutoPageNumber',node('input'));pageField.type='checkbox';pageField.id='writer-story-page-number';
  const suffix=storyField('writerAfterPageNumber',node('input'));suffix.id='writer-story-after';suffix.maxLength=4096;
  const storyAlign=storyField('ribbonAlignment',node('select'));storyAlign.id='writer-story-align';
  for(const [value,key]of [['','writerStoryDefaultAlign'],['start','writerAlignLeft'],['center','writerAlignCenter'],['end','writerAlignRight']] as const){const o=node('option',t(key));o.value=value;storyAlign.append(o);}
  const distance=storyField('writerStoryDistance',node('input'));distance.id='writer-story-distance';distance.type='number';distance.min='0';distance.max='1584';distance.step='0.05';
  const pageStart=storyField('writerPageStart',node('input'));pageStart.id='writer-story-page-start';pageStart.type='number';pageStart.min='1';pageStart.max='32767';pageStart.step='1';
  let storyDraft:WriterStoryParagraph[]=[{text:''}],paragraphIndex=0,loadedStory='';
  const paragraphActions=node('div','','writer-story-actions');
  const addStoryParagraph=button(t('writerStoryAddParagraph'),()=>safe(()=>{
    storeStoryParagraph();if(storyDraft.length>=16)return;const previous=storyDraft[paragraphIndex]!;
    storyDraft.splice(paragraphIndex+1,0,{text:'',...(previous.styleId?{styleId:previous.styleId}:{}),...(previous.runStyle?{runStyle:previous.runStyle}:{})});
    paragraphIndex++;refreshStoryParagraphs();loadStoryParagraph();
  }),'writer-story-add-paragraph');
  const removeStoryParagraph=button(t('writerStoryRemoveParagraph'),()=>safe(()=>{
    if(storyDraft.length<=1)return;storyDraft.splice(paragraphIndex,1);paragraphIndex=Math.min(paragraphIndex,storyDraft.length-1);refreshStoryParagraphs();loadStoryParagraph();
  }),'writer-story-remove-paragraph');
  paragraphActions.append(addStoryParagraph,removeStoryParagraph);storyDialog.append(paragraphActions);
  function refreshStoryParagraphs(){
    paragraphChoice.replaceChildren();
    for(let i=0;i<storyDraft.length;i++){const o=node('option',host.number(i+1));o.value=String(i);paragraphChoice.append(o);}
    paragraphChoice.value=String(paragraphIndex);addStoryParagraph.disabled=storyDraft.length>=16;removeStoryParagraph.disabled=storyDraft.length<=1;
  }
  function storeStoryParagraph(){
    const old=storyDraft[paragraphIndex]!;
    storyDraft[paragraphIndex]={text:storyText.value,...(pageField.checked?{pageNumber:true,...(suffix.value?{after:suffix.value}:{})}:{}),...(storyAlign.value?{alignment:storyAlign.value as 'start'|'center'|'end'}:{}),...(old.styleId?{styleId:old.styleId}:{}),...(old.runStyle?{runStyle:old.runStyle}:{})};
  }
  function loadStoryParagraph(){
    const p=storyDraft[paragraphIndex]!;storyText.value=p.text;pageField.checked=!!p.pageNumber;suffix.value=p.after??'';suffix.disabled=!pageField.checked;storyAlign.value=p.alignment??'';
  }
  const changeStoryParagraph=()=>{const next=Number(paragraphChoice.value);if(next===paragraphIndex||!storyDraft[next])return;storeStoryParagraph();paragraphIndex=next;loadStoryParagraph();};
  paragraphChoice.oninput=changeStoryParagraph;paragraphChoice.onchange=changeStoryParagraph;
  const storyNote=node('p',t('writerStoryInheritance'),'muted');storyDialog.append(storyNote);
  const storyButtons=node('div','','writer-story-actions');
  const storyCancel=button(t('cancel'),()=>storyDialog.close());
  const storyLink=button(t('writerLinkPrevious'),()=>safe(()=>{
    if(host.composing()||host.legacyWriter)return;
    if(host.execute(linkWriterPageStory(host.snapshot(),storySection.value,storyKind.value as 'header'|'footer',storyVariant.value as WriterStoryVariant))){storyDialog.close();host.render();}
  }),'writer-story-link');
  const storyClear=button(t('writerClearStory'),()=>safe(()=>{
    if(host.composing()||host.legacyWriter)return;
    if(host.execute(clearWriterPageStory(host.snapshot(),storySection.value,storyKind.value as 'header'|'footer',storyVariant.value as WriterStoryVariant,crypto.randomUUID()))){storyDialog.close();host.render();}
  }),'writer-story-clear');
  const applyNumber=button(t('writerPageNumberApply'),()=>safe(()=>{
    if(host.composing()||host.legacyWriter)return;
    if(host.execute(setWriterPageNumberStart(host.snapshot(),storySection.value,pageStart.value===''?undefined:pageStart.valueAsNumber))){storyDialog.close();host.render();}
  }),'writer-page-number-apply');
  const storyApply=button(t('writerApplyPage'),()=>safe(()=>{
    if(host.composing()||host.legacyWriter)return;
    const kind=storyKind.value as 'header'|'footer';
    storeStoryParagraph();
    const command=setWriterPageStory(host.snapshot(),storySection.value,kind,{text:storyDraft[0]!.text,paragraphs:storyDraft,variant:storyVariant.value as WriterStoryVariant,differentFirstPage:firstPage.checked,differentEvenOddPages:evenOdd.checked,pageNumberStart:pageStart.value===''?null:pageStart.valueAsNumber,distance:Math.round(distance.valueAsNumber*20)*EMU_PER_TWIP},crypto.randomUUID());
    if(host.execute(command)){storyDialog.close();host.render();}
  }),'writer-story-apply');storyApply.classList.add('solid');storyButtons.append(storyLink,storyClear,applyNumber,storyCancel,storyApply);storyDialog.append(storyButtons);root.append(storyDialog);
  function loadStory(force=false){
    const identity=JSON.stringify([storySection.value,storyKind.value,storyVariant.value]);
    if(!force&&loadedStory===identity)return;loadedStory=identity;
    const doc=modelOf(host.snapshot()),s=doc.sections.find(v=>v.id===storySection.value)!;storyLink.disabled=doc.sections[0]?.id===s.id;
    const kind=storyKind.value as 'header'|'footer',ref=effectivePageStory(doc,s.id,kind,storyVariant.value as WriterStoryVariant),story=ref?doc.pageStories?.[ref]:undefined;
    if(story){const {kind:_,additionalParagraphs,...first}=story;storyDraft=[first,...additionalParagraphs??[]];}else storyDraft=[{text:''}];
    paragraphIndex=0;refreshStoryParagraphs();loadStoryParagraph();
    firstPage.checked=!!s.differentFirstPage||!ref&&storyVariant.value==='first';evenOdd.checked=!!doc.differentEvenOddPages||!ref&&storyVariant.value==='even';
    pageStart.value=s.pageNumberStart===undefined?'':String(s.pageNumberStart);
    const key=kind==='header'?'headerDistance':'footerDistance',margin=s.page.margins[kind==='header'?'top':'bottom'];
    distance.max=String(Math.floor(margin/EMU_PER_TWIP)/20);
    distance.value=String((s.pageExtras?.[key]??(ref?0:Math.min(457200,Math.floor(margin/2/EMU_PER_TWIP)*EMU_PER_TWIP)))/EMU_PER_TWIP/20);
  }
  for(const control of [storySection,storyKind,storyVariant]){control.oninput=()=>loadStory();control.onchange=()=>loadStory();}pageField.onchange=()=>{suffix.disabled=!pageField.checked;};
  const storyButton=button(t('writerRunningStories'),()=>safe(()=>{
    if(host.legacyWriter||host.composing())return;
    storySection.replaceChildren();for(const [index,s]of modelOf(host.snapshot()).sections.entries()){const o=node('option',t('writerSectionNumber',{number:host.number(index+1)}));o.value=s.id;storySection.append(o);}
    storySection.value=state.pageSectionId??modelOf(host.snapshot()).sections[0]!.id;loadStory(true);storyDialog.showModal();
  }),'writer-running-stories');storyButton.disabled=!!host.legacyWriter;pageBarControls.append(storyButton);
  root.insertBefore(pageBarControls,note);
  const metricsBar=node('div','','writer-table-controls');
  for(const [key,label] of [['indent','writerIndent'],['rightIndent','writerRightIndent'],['firstLineIndent','writerFirstLineIndent'],['spaceBefore','writerSpaceBefore'],['spaceAfter','writerSpaceAfter'],['lineHeight','writerLineHeight']] as const){
    const wrapper=node('label','','writer-format-field'),input=node('input');input.type='number';input.min=key==='indent'||key==='firstLineIndent'?'-1584':'0';if(key==='rightIndent'||key==='firstLineIndent')input.dataset.modernOnly='true';input.max='1584';input.step='0.05';input.dataset.metric=key;input.id='writer-'+key;input.setAttribute('aria-label',t(label));
    wrapper.append(node('span',t(label)),input);metricsBar.append(wrapper);metricFields.push(input);
    input.onchange=()=>safe(()=>{const range=editingRange();if(!range||host.composing())return;if(!Number.isFinite(input.valueAsNumber)||!input.checkValidity())throw new OfficeError('invalid','Invalid paragraph metric');if(host.execute(setWriterParagraphMetrics(host.snapshot(),range,{[key]:emu(input)})))restoreRange(range);});
  }
  const spacingMode=field('writerLineSpacing',node('select'),false);spacingMode.id='writer-custom-spacing-mode';
  for(const [value,key] of [['multiple','writerSpacingMultiple'],['exact','writerSpacingExact'],['minimum','writerSpacingAtLeast']] as const){const option=node('option',t(key));option.value=value;spacingMode.append(option);}
  const spacingValue=field('writerLineSpacing',node('input'),false);spacingValue.type='number';spacingValue.id='writer-custom-spacing-value';spacingValue.min='.05';spacingValue.max='1584';spacingValue.step='.05';spacingValue.value='1';
  spacingMode.onchange=()=>{spacingMode.dataset.pending='true';spacingValue.value=spacingMode.value==='multiple'?'1':'12';spacingValue.focus();};spacingValue.oninput=()=>{spacingMode.dataset.pending='true';};
  tool('writerApplyPage','writer-custom-spacing-apply',()=>{
    const value=spacingValue.valueAsNumber;if(!Number.isFinite(value)||value<=0)throw new OfficeError('invalid','Invalid spacing');
    const patch=spacingMode.value==='multiple'?{lineMultiple:Math.round(value*240)}:spacingMode.value==='exact'?{lineHeight:Math.round(value*20)*EMU_PER_TWIP}:{minLineHeight:Math.round(value*20)*EMU_PER_TWIP};
    delete spacingMode.dataset.pending;applyParagraphFormat(patch);
  });
  function applyParagraphMetrics(value:Parameters<typeof setParagraphMetrics>[2]):void{
    const sel=currentSelection();if(sel&&!host.legacyWriter&&!host.composing()&&host.execute(setParagraphMetrics(host.snapshot(),sel.id,value))){select(sel.id,sel.start,sel.end,true);scheduleLayout();}
  }
  const advancedField=(label:MessageKey,id:string,type:string)=>{
    const wrapper=node('label','','writer-format-field'),input=node('input');input.id=id;input.type=type;input.dataset.modernOnly='true';input.setAttribute('aria-label',t(label));wrapper.append(node('span',t(label)),input);metricsBar.append(wrapper);formatFields.push({element:input,range:false});return input;
  };
  for(const [key,id,label]of [['keepNext','writer-keep-next','writerKeepNext'],['keepLines','writer-keep-lines','writerKeepLines'],['widowControl','writer-widow-control','writerWidowControl'],['pageBreakBefore','writer-page-break-before','writerPageBreakBefore']] as const){
    const control=advancedField(label,id,'checkbox');
    control.onchange=()=>safe(()=>applyParagraphMetrics({[key]:control.checked}));
  }
  const contextual=advancedField('writerContextualSpacing','writer-contextual-spacing','checkbox');contextual.onchange=()=>safe(()=>applyParagraphMetrics({contextualSpacing:contextual.checked}));
  const rule=advancedField('writerBottomRule','writer-bottom-rule','checkbox'),ruleColor=advancedField('writerRuleColor','writer-rule-color','color'),ruleWidth=advancedField('writerRuleWidth','writer-rule-width','number'),ruleSpace=advancedField('writerRuleSpace','writer-rule-space','number');
  ruleWidth.min='.25';ruleWidth.max='12';ruleWidth.step='.125';ruleWidth.value='1';ruleSpace.min='0';ruleSpace.max='31';ruleSpace.step='1';ruleSpace.value='4';ruleColor.value='#4f81bd';
  const applyRule=()=>safe(()=>{
    if(!rule.checked){applyParagraphMetrics({paragraphBottomBorder:null});return;}
    const width=ruleWidth.valueAsNumber,space=ruleSpace.valueAsNumber,c=ruleColor.value;
    if(!Number.isFinite(width)||width<.25||width>12||!Number.isInteger(width*8)||!Number.isInteger(space)||space<0||space>31||!/^#[a-f0-9]{6}$/i.test(c))throw new OfficeError('invalid','Invalid paragraph rule');
    applyParagraphMetrics({paragraphBottomBorder:{width:Math.round(width*EMU_PER_POINT),space:space*EMU_PER_POINT,color:{kind:'rgba',red:parseInt(c.slice(1,3),16),green:parseInt(c.slice(3,5),16),blue:parseInt(c.slice(5,7),16),alpha:255}}});
  });
  rule.onchange=applyRule;ruleColor.onchange=ruleWidth.onchange=ruleSpace.onchange=()=>{if(rule.checked)applyRule();};
  const listType=field('slideParagraphList',node('select'),false);listType.id='writer-list-type';listType.dataset.modernOnly='true';
  for(const [value,label]of [['none','slideListNone'],['bullet','slideListBullets'],['decimal','slideListNumbers']] as const){const option=node('option',t(label));option.value=value;listType.append(option);}
  const listLevel=field('slideListLevel',node('select'),false);listLevel.id='writer-list-level';listLevel.dataset.modernOnly='true';
  for(let i=0;i<9;i++){const option=node('option',host.number(i+1));option.value=String(i);listLevel.append(option);}
  const currentList=()=>{
    const sel=currentSelection();if(!sel)return undefined;
    const snapshot=host.snapshot(),model=modelOf(snapshot),paragraph=locateParagraph(snapshot,sel.id).paragraph,ref=writerEffectiveStyle(model,paragraph).writerList;
    return {sel,snapshot,ref,kind:ref?.numId?model.numbering?.lists[String(ref.numId)]?.levels[ref.level]?.format??'none':'none'} as const;
  };
  function applyList(kind:'none'|'bullet'|'decimal',level:number):void{
    const current=currentList();if(!current||host.legacyWriter||host.composing())return;
    const {sel,snapshot}=current;
    if(host.execute(setWriterList(snapshot,sel.id,kind,level))){syncControls();scheduleLayout();}
  }
  listType.onchange=()=>safe(()=>{const kind=listType.value as 'none'|'bullet'|'decimal',level=currentList()?.ref?.level??0;applyList(kind,level);});
  listLevel.onchange=()=>safe(()=>{const level=Number(listLevel.value),kind=currentList()?.kind??'none';if(kind!=='none')applyList(kind,level);});
  const start=advancedField('writerListStart','writer-list-start','number');start.min='1';start.max='32767';start.step='1';start.value='1';
  const restart=button(t('writerListRestart'),()=>safe(()=>{const sel=currentSelection();if(sel&&!host.legacyWriter&&host.execute(restartWriterList(host.snapshot(),sel.id,start.valueAsNumber))){select(sel.id,sel.start,sel.end,true);scheduleLayout();}}),'writer-list-restart');metricsBar.append(restart);
  root.insertBefore(metricsBar,note);
  function join(id:string,direction:'previous'|'next'):void{
    const d=modelOf(host.snapshot());
    const groups:DeepReadonly<WriterBlock[]>[]=[];
    for(const section of d.sections){
      groups.push(section.blocks);
      for(const b of section.blocks)if(b.type==='table')for(const r of b.rows)for(const c of r.cells)groups.push(c.blocks);
    }
    for(const blocks of groups){
      const index=blocks.findIndex(b=>b.id===id);if(index<0)continue;
      const a=direction==='previous'?blocks[index-1]:blocks[index],b=direction==='previous'?blocks[index]:blocks[index+1];
      if(a?.type!=='paragraph'||b?.type!=='paragraph')return;
      const offset=paragraphText(host.snapshot(),a.id).length;
      if(host.execute(joinParagraphs(host.snapshot(),a.id,b.id))){state.paragraphId=a.id;state.start=offset;state.end=offset;state.focus=true;host.render();}return;
    }
  }
  let index=0;
  function renderImageCard(image:DeepReadonly<Extract<Paragraph['runs'][number],{type:'image'}>>,parent:HTMLElement):void{
      const r=modelOf(host.snapshot()).resources[image.resourceId],card=node('div','','writer-image-card');card.dataset.imageId=image.id;
      if(r?.dataBase64&&(r.mimeType==='image/png'||r.mimeType==='image/jpeg')){const preview=node('img');preview.alt=t(image.nativeEmbeddedWorkbookId?'compatibilityLockedObject':'writerImage');preview.src='data:'+r.mimeType+';base64,'+r.dataBase64;preview.width=Math.max(1,Math.min(480,Math.round(image.width/EMU_PER_CSS_PIXEL)));card.append(preview);}
      if(image.nativeEmbeddedWorkbookId){card.append(node('span',t('compatibilityLockedObject'),'compat-locked'));parent.append(card);return;}
      const label=node('label','','writer-format-field'),width=node('input');width.type='number';width.min='1';width.max='1584';width.step='0.05';width.value=String(Math.round(image.width/EMU_PER_TWIP)/20);width.setAttribute('aria-label',t('writerImageWidth'));width.className='writer-image-width';
      label.append(node('span',t('writerImageWidth')),width);
      width.onchange=()=>safe(()=>{if(host.composing())return;const n=Math.round(width.valueAsNumber*20)*EMU_PER_TWIP;if(host.execute(resizeInlineImage(host.snapshot(),image.id,n)))host.render();});
      const remove=button(t('writerRemoveImage'),()=>safe(()=>{if(!host.composing()&&host.execute(removeInlineImage(host.snapshot(),image.id)))host.render();}),'writer-remove-image');
      const actions=node('div','','writer-table-controls');actions.append(label,remove);
      for(const [mode,key]of [['fit','writerFitImage'],['original','writerOriginalImage']] as const)actions.append(button(t(key),()=>safe(()=>{if(!host.composing()&&host.execute(fitWriterImage(host.snapshot(),image.id,mode)))host.render();})));
      card.append(actions);parent.append(card);
  }
  function renderParagraph(p:DeepReadonly<WriterBlock>,parent:HTMLElement,cell?:{row:number;column:number}):void{
    if(p.type==='paragraph'&&!cell&&p.runs.length===1&&p.runs[0]?.type==='image'){renderImageCard(p.runs[0],parent);return;}
    if(p.type!=='paragraph'){
      const indicator=node('p',t(p.type==='page-break'?'writerPageBreak':'writerUnsupportedBlock'),'writer-block-note');parent.append(indicator);return;
    }
    const input=node('textarea','','writer-paragraph draft-text');input.id=inputId(index++);input.dataset.paragraphId=p.id;
    const d=modelOf(host.snapshot()),named=p.styleId??d.defaultParagraphStyleId,style=resolveTextStyle(d.defaultTextStyle,d.styles,named?[named]:[],p.style??{}).style;
    input.dir=style.paragraphDirection??'auto';if(style.language)input.lang=style.language;input.rows=cell?2:3;input.setAttribute('aria-label',cell?t('writerCell',{row:host.number(cell.row+1),column:host.number(cell.column+1)})+' · '+host.number(index):t('textLabel')+' '+host.number(index));input.value=paragraphText(host.snapshot(),p.id);
    if(cell){input.classList.add('writer-cell-input');input.dataset.row=String(cell.row);input.dataset.column=String(cell.column);}
    inputs.set(p.id,input);parent.append(input);
    const pictures=p.runs.filter(r=>r.type==='image');
    if(pictures.length){parent.append(node('p',t('writerInlineImageNote'),'muted'));for(const picture of pictures)renderImageCard(picture,parent);}
    const commit=()=>{
      try{
        const s=host.snapshot(),old=paragraphText(s,p.id),change=paragraphEditDiff(old,input.value);
        if(change){if(old.slice(change.start,change.end).includes(OBJECT_REPLACEMENT)||change.replacement.includes(OBJECT_REPLACEMENT))throw new OfficeError('unsupported','Use the explicit image actions to change inline objects');
          if(!host.execute(replaceParagraphRange(s,p.id,change.start,change.end,change.replacement,crypto.randomUUID())))input.value=paragraphText(host.snapshot(),p.id);}
      }catch(error){input.value=paragraphText(host.snapshot(),p.id);host.error(error);}
      readSelection(input,p.id);scheduleLayout();
    };
    input.addEventListener('compositionstart',()=>{host.setComposing(true);syncControls();});
    input.addEventListener('compositionend',()=>{host.setComposing(false);commit();syncControls();});
    input.oninput=event=>{if(!host.composing()&&!(event as InputEvent).isComposing)commit();};
    input.onfocus=()=>readSelection(input,p.id);input.onselect=()=>readSelection(input,p.id);input.onkeyup=()=>readSelection(input,p.id);
    input.onpointerup=()=>readSelection(input,p.id);
    for(const event of ['copy','cut'] as const)input.addEventListener(event,e=>{
      if(input.value.slice(input.selectionStart,input.selectionEnd).includes(OBJECT_REPLACEMENT)){
        e.preventDefault();host.error(new OfficeError('unsupported','Plain text clipboard cannot represent images'));
      }
    });
    input.onpaste=e=>{
      if(host.composing())return;
      e.preventDefault();safe(()=>{
        const raw=e.clipboardData?.getData('text/plain');if(raw===undefined)return;
        const start=paragraphBoundary(p.id,input.selectionStart),end=paragraphBoundary(p.id,input.selectionEnd);
        if(input.value.slice(start,end).includes(OBJECT_REPLACEMENT)||raw.includes(OBJECT_REPLACEMENT))throw new OfficeError('unsupported','Plain text paste cannot replace images');
        if(!/[\r\n]/.test(raw)){
          if(host.execute(replaceParagraphRange(host.snapshot(),p.id,start,end,raw,crypto.randomUUID()))){
            input.value=paragraphText(host.snapshot(),p.id);select(p.id,start+raw.length,start+raw.length,true);scheduleLayout();
          }
        }else{
          const change=replaceWriterRange(host.snapshot(),{anchor:{paragraphId:p.id,offset:start},focus:{paragraphId:p.id,offset:end}},raw,crypto.randomUUID());
          if(host.execute(change.command)){state.paragraphId=change.caret.paragraphId;state.start=state.end=change.caret.offset;state.focus=true;host.render();}
        }
      });
    };
    input.onkeydown=e=>{
      if(host.composing()||e.isComposing||e.key==='Process'||e.ctrlKey||e.metaKey||e.altKey)return;
      if(e.key==='Enter'&&!e.shiftKey){e.preventDefault();readSelection(input,p.id);safe(split);}
      else if(e.key==='Backspace'&&input.selectionStart===0&&input.selectionEnd===0){e.preventDefault();safe(()=>join(p.id,'previous'));}
      else if(e.key==='Delete'&&input.selectionStart===input.value.length&&input.selectionEnd===input.value.length){e.preventDefault();safe(()=>join(p.id,'next'));}
    };
  }
  function renderTable(table:DeepReadonly<Table>):void{
    const wrap=node('div','','writer-table-wrap');
    const grid=node('table','','writer-edit-table');grid.dataset.tableId=table.id;grid.setAttribute('aria-label',t('writerTable'));
    const columns=node('colgroup');const sum=table.columnWidths.reduce((a,b)=>a+b,0);
    for(const width of table.columnWidths){const col=node('col');col.style.width=String(width/sum*100)+'%';columns.append(col);}
    const body=node('tbody');grid.append(columns,body);
    for(let row=0;row<table.rows.length;row++){
      const tr=node('tr');body.append(tr);
      for(let column=0;column<table.columnWidths.length;column++){
        const cell=table.rows[row]!.cells[column]!;if(cell.coveredBy)continue;
        const td=node('td');td.dataset.cellId=cell.id;
        if(cell.merge){td.rowSpan=cell.merge.rows;td.colSpan=cell.merge.columns;}
        tr.append(td);for(const p of cell.blocks)renderParagraph(p,td,{row,column});
      }
    }
    wrap.append(grid);edit.append(wrap);
  }
  if(!pageMode)for(const [i,section] of modelOf(host.snapshot()).sections.entries()){
    if(i>0)edit.append(node('p',t('writerSectionNumber',{number:host.number(i+1)}),'writer-block-note'));
    for(const p of section.blocks)if(p.type==='table')renderTable(p);else renderParagraph(p,edit);
  }
  if(!pageMode&&(!state.paragraphId||!inputs.has(state.paragraphId))){state.paragraphId=inputs.keys().next().value;state.start=0;state.end=0;}
  const initial=activeParagraph();if(initial){initial.setSelectionRange(state.start,state.end);if(state.focus){state.focus=false;requestAnimationFrame(()=>{if(initial.isConnected)initial.focus({preventScroll:true});});}}
  const pageEdit=button(t(pageMode?'ribbonTextView':'writerPageEdit'),()=>safe(()=>{
    if(host.composing())return;
    if(pageMode){state.pageMode=false;state.focus=true;state.continuous=false;}
    else{state.pageMode=true;state.continuous=false;if(state.paragraphId)state.pageRange={anchor:{paragraphId:state.paragraphId,offset:state.start},focus:{paragraphId:state.paragraphId,offset:state.end}};}
    host.render();
  }),pageMode?'writer-exit-page-edit':'writer-page-edit');root.insertBefore(pageEdit,controls);
  const continuousToggle=button(t('writerContinuous'),()=>safe(()=>{
    if(host.composing()||!state.paragraphId)return;
    if(state.continuous&&!pageMode){state.continuous=false;state.groupRange=undefined;state.focus=true;host.render();return;}
    if(pageMode)state.pageMode=false;
    writerTextGroup(host.snapshot(),state.paragraphId);state.continuous=true;
    state.groupRange={anchor:{paragraphId:state.paragraphId,offset:state.start},focus:{paragraphId:state.paragraphId,offset:state.end}};host.render();
  }),'writer-continuous');
  continuousToggle.disabled=!state.paragraphId||host.composing();
  root.insertBefore(continuousToggle,controls);
  if(!pageMode&&state.continuous&&state.paragraphId){
    try{
      let group=writerTextGroup(host.snapshot(),state.paragraphId);
      if(group.text.includes('\r'))throw new OfficeError('unsupported','Continuous native input cannot preserve raw CR');
      root.dataset.continuous='true';continuousToggle.textContent=t('writerExitContinuous');
      const panel=node('section','','writer-continuous-panel'),toolbar=node('div','','writer-controls'),input=node('textarea','','writer-continuous-input draft-text');
      input.id='writer-continuous-text';input.rows=14;input.dir='auto';input.setAttribute('aria-label',t('writerContinuous'));input.value=group.text;
      const help=node('p',t('writerContinuousNote'),'muted');panel.append(toolbar,help,input);edit.append(panel);
      function currentRange():WriterRange{
        const start=nearestBoundary(group.text,input.selectionStart),end=nearestBoundary(group.text,input.selectionEnd);
        return {anchor:textGroupPoint(group,input.selectionDirection==='backward'?end:start),focus:textGroupPoint(group,input.selectionDirection==='backward'?start:end)};
      }
      function storeRange():void{
        if(host.composing())return;
        const r=currentRange();continuousRange=r;state.groupRange=r;state.paragraphId=r.focus.paragraphId;state.start=state.end=r.focus.offset;
        syncControls();follow();paint();
      }
      function setGroupRange(r:WriterRange):void{
        const a=textGroupOffset(group,r.anchor),b=textGroupOffset(group,r.focus);input.setSelectionRange(Math.min(a,b),Math.max(a,b),a>b?'backward':'forward');
        storeRange();
      }
      try{if(state.groupRange)setGroupRange(state.groupRange);else{input.setSelectionRange(0,0);storeRange();}}catch{input.setSelectionRange(0,0);storeRange();}
      continuousPick=(id,offset)=>{try{setGroupRange({anchor:{paragraphId:id,offset},focus:{paragraphId:id,offset}});input.focus({preventScroll:true});return true;}catch{return false;}};
      let captured:{start:number;end:number;revision:number}|undefined;
      input.addEventListener('beforeinput',()=>{if(!host.composing())captured={start:input.selectionStart,end:input.selectionEnd,revision:host.snapshot().revision};});
      const commit=()=>{
        try{
          const old=group.text,next=input.value;
          let diff=paragraphEditDiff(old,next);
          // Use a captured native selection when its replacement exactly
          // explains the input; this avoids ambiguity across identical runs.
          if(diff&&captured&&captured.revision===host.snapshot().revision){
            const {start,end}=captured,suffix=old.slice(end),prefix=old.slice(0,start);
            if(start<=end&&next.length>=prefix.length+suffix.length&&next.startsWith(prefix)&&next.endsWith(suffix)&&nearestBoundary(old,start)===start&&nearestBoundary(old,end)===end)
              diff={start,end,replacement:next.slice(start,next.length-suffix.length)};
          }
          captured=undefined;
          if(diff){
            const range={anchor:textGroupPoint(group,diff.start),focus:textGroupPoint(group,diff.end)};
            const change=replaceWriterRange(host.snapshot(),range,diff.replacement,crypto.randomUUID());
            if(!host.execute(change.command)){input.value=group.text;return;}
            group=writerTextGroup(host.snapshot(),change.caret.paragraphId);input.value=group.text;setGroupRange({anchor:change.caret,focus:change.caret});
          }
          storeRange();scheduleLayout();
        }catch(error){input.value=group.text;captured=undefined;host.error(error);}
      };
      input.addEventListener('compositionstart',()=>{host.setComposing(true);});
      input.addEventListener('compositionend',()=>{host.setComposing(false);commit();});
      input.oninput=e=>{if(!host.composing()&&!(e as InputEvent).isComposing)commit();};
      input.onselect=storeRange;input.onkeyup=storeRange;input.onpointerup=storeRange;
      input.addEventListener('copy',e=>{if(input.value.slice(input.selectionStart,input.selectionEnd).includes(OBJECT_REPLACEMENT)){e.preventDefault();host.error(new OfficeError('unsupported','Object marker cannot be copied as text'));}});
      for(const [key,label] of [['bold','writerBold'],['italic','writerItalic'],['underline','writerUnderline']] as const){
        const b=button(t(label),()=>safe(()=>{
          if(host.composing())return;const range=currentRange(),segments=resolveWriterRange(host.snapshot(),range).segments;
          const doc=modelOf(host.snapshot());let all=true,count=0;
          for(const seg of segments){
            const p=seg.paragraph,named=p.styleId??doc.defaultParagraphStyleId,base=resolveTextStyle(doc.defaultTextStyle,doc.styles,named?[named]:[],p.style??{}).style;let offset=0;
            for(const r of p.runs){const end=offset+inlineText(r).length;if(r.type==='text'&&offset<seg.end&&end>seg.start){count++;all=all&&resolveTextStyle(base,doc.styles,r.styleId?[r.styleId]:[],r.style??{}).style[key]===true;}offset=end;}
          }
          if(count&&host.execute(formatWriterRange(host.snapshot(),range,{[key]:!all},crypto.randomUUID()))){setGroupRange(range);input.focus({preventScroll:true});scheduleLayout();}
        }),'writer-continuous-'+key);b.onmousedown=e=>e.preventDefault();toolbar.append(b);
      }
      requestAnimationFrame(()=>{if(input.isConnected){input.focus({preventScroll:true});storeRange();}});
    }catch(error){state.continuous=false;state.groupRange=undefined;host.error(error);}
  }
  function openWriterContext(anchor:HTMLElement,position:{x:number;y:number}):void{
    if(host.composing()||!currentSelection())return;syncControls();
    const commands:ContextCommand[]=[
      {id:'writer-copy-format'},{id:'writer-paste-format'},{id:'writer-bold',quick:true},{id:'writer-italic',quick:true},{id:'writer-underline',quick:true},{id:'writer-clear-character'},
      {id:'writer-select-paragraph',label:t('writerSelectParagraph'),action:()=>safe(()=>{const p=selectedParagraph();if(p)select(p.id,0,paragraphBoundaries(p).at(-1)!,true);}),separator:true},{id:'writer-align-start'},{id:'writer-align-center'},{id:'writer-align-end'},{id:'writer-align-justify'}
    ];
    if(contextTable())commands.push({id:'writer-table-row-above',separator:true},{id:'writer-table-add-row',label:t('writerInsertRowBelow')},{id:'writer-table-column-left'},{id:'writer-table-add-column',label:t('writerInsertColumnRight')},{id:'writer-table-delete-row',separator:true},{id:'writer-table-delete-column'},{id:'writer-table-split-cell'});
    else commands.push({id:'writer-page-break',separator:true},{id:'writer-insert-table'});
    openOfficeContextMenu(root,anchor,position,commands,t('officeContextMenu'));
  }
  function navigateTableTab(backward:boolean):boolean{
    const c=contextTable();if(!c)return false;
    // Visit owning cells only; merged coverage is not another editable cell.
    const slots=c.table.rows.flatMap((row,r)=>row.cells.flatMap((cell,col)=>cell.coveredBy?[]:[{r,col}]));
    const index=slots.findIndex(x=>x.r===c.row&&x.col===c.column),next=slots[index+(backward?-1:1)];
    if(next){
      const p=c.table.rows[next.r]!.cells[next.col]!.blocks.find(b=>b.type==='paragraph');if(p)select(p.id,0,0,true);
    }else if(!backward&&unmergedTable())changeTable(x=>insertTableRow(host.snapshot(),x.tableId,x.table.rows.length,crypto.randomUUID()),1,-c.column);
    return true;
  }
  if(pageMode){
    panes.remove();note.hidden=true;
    root.classList.add('writer-page-mode');
    root.append(nativeWriterPage(host,state,{ready(controller){native=controller;},selection(){syncControls();continuousToggle.disabled=!state.paragraphId||host.composing();},context:openWriterContext,tableTab:navigateTableTab,brush:applyBrush,cancelBrush}));
  }
  function openFind(){
    if(host.composing()||state.find?.open)return;
    const find=state.find??={open:false,query:'',replacement:'',matchCase:false,searched:false,page:0};
    find.open=true;find.selected=undefined;find.searched=false;find.changed=undefined;find.page=0;
    // Search navigation targets actual body paragraphs, including table cells.
    if(state.continuous){state.continuous=false;state.groupRange=undefined;}
    host.render();
  }
  root.addEventListener('keydown',event=>{
    if(host.composing()||event.isComposing||root.querySelector('dialog[open]'))return;
    if(!state.find?.open&&documentFindShortcut(event)){event.preventDefault();event.stopPropagation();openFind();return;}
    if(!(event.target instanceof HTMLElement)||!event.target.matches('.writer-native-input,.writer-paragraph,.writer-continuous-input'))return;
    const key=event.key.toLowerCase(),mod=event.ctrlKey||event.metaKey;
    let action:(()=>void)|undefined;
    if(mod&&event.altKey&&!event.shiftKey&&key==='c')action=copyTextFormat;
    else if(mod&&event.altKey&&!event.shiftKey&&key==='v')action=pasteTextFormat;
    else if(event.shiftKey&&!mod&&!event.altKey&&key==='f3')action=cycleCase;
    else if(mod&&event.shiftKey&&!event.altKey&&(key==='+'||event.code==='Equal'))action=()=>script('superscript');
    else if(mod&&event.shiftKey&&!event.altKey&&(key==='_'||key==='-'||event.code==='Minus'))action=()=>script('subscript');
    else if(mod&&!event.shiftKey&&!event.altKey){
      if(key==='b'||key==='i'||key==='u')action=()=>format(key==='b'?'bold':key==='i'?'italic':'underline');
      else if(key==='j'||key==='l'||key==='e'||key==='r')action=()=>applyParagraphFormat({alignment:key==='j'?'justify':key==='l'?'start':key==='e'?'center':'end'});
      else if(key==='1'||key==='2'||key==='5')action=()=>applyParagraphFormat({lineMultiple:key==='1'?240:key==='2'?480:360});
      else if(key==='enter'&&!contextTable())action=pageBreakAtSelection;
      else if(key===' ')action=clearCharacter;
    }
    if(action){event.preventDefault();event.stopPropagation();safe(action);}
  },true);
  const findButton=button(t('cellFindReplace'),openFind,'writer-find-open');
  if(state.find?.open){
    const dialog=documentFindDialog({
      t,number:host.number,find:options=>findWriterText(host.snapshot(),options),
      replace:(options,replacement,key)=>replaceWriterText(host.snapshot(),options,replacement,()=>crypto.randomUUID(),key),
      commit:plan=>{if(!plan.command||!host.execute(plan.command))return false;state.start=state.end=0;state.pageRange=undefined;host.render();return true;},
      navigate:(hit,focus)=>{select(hit.ownerId,hit.start,hit.end,focus);if(!pageMode)inputs.get(hit.ownerId)?.scrollIntoView({block:'nearest'});},
      location:hit=>t('writerSectionNumber',{number:host.number(hit.location)}),
      close:()=>{}
    },state.find);root.append(dialog);queueMicrotask(()=>{if(root.isConnected&&!dialog.open)dialog.showModal();});
  }
  const shortcut=(key:MessageKey,id:string,tab:string)=>{const b=button(t(key),()=>root.querySelector<HTMLButtonElement>('.office-ribbon-tab[data-ribbon-tab="'+tab+'"]')?.click(),id);return b;};
  const pick=(...ids:string[])=>ribbonNodes(root,...ids);
  installRibbon(root,state,t,[
    {id:'home',label:'ribbonHome',groups:[
      {label:'writerFormatPainter',rows:[pick('writer-format-brush'),pick('writer-copy-format','writer-paste-format')]},
      {label:'ribbonFont',rows:[pick('writer-font-family','writer-font-size','writer-change-case','writer-underline-style'),pick('writer-bold','writer-italic','writer-underline','writer-strike','writer-superscript','writer-subscript','writer-text-color','writer-shading-apply','writer-shading','writer-shading-clear','writer-clear-character')]},
      {label:'ribbonParagraph',rows:[pick('writer-align-start','writer-align-center','writer-align-end','writer-align-justify','writer-list-type'),pick('writer-list-level','writer-paragraph-direction','writer-line-spacing')]},
      {label:'ribbonStyles',rows:[...(host.legacyWriter?[]:[[styleGallery]]),pick('writer-paragraph-style','writer-heading-level')]},{label:'writerManageStyles',rows:[pick('writer-character-style','writer-style-reset'),pick('writer-create-style','writer-manage-styles')]},{label:'ribbonEditing',rows:[[findButton]]},
      {label:'ribbonInsert',rows:[[shortcut('writerTable','writer-ribbon-table','insert'),shortcut('ribbonPictures','writer-ribbon-pictures','insert')],pick('writer-page-break')]},{label:'ribbonPageSetup',rows:[[shortcut('ribbonMargins','writer-ribbon-layout','layout')],[shortcut('ribbonTypography','writer-ribbon-typography','format')]]}
    ]},
    {id:'insert',label:'ribbonInsert',groups:[
      {label:'writerTable',rows:[pick('writer-table-rows','writer-table-columns','writer-insert-table'),pick('writer-table-add-row','writer-table-delete-row','writer-table-add-column','writer-table-delete-column')]},{label:'writerTable',rows:[pick('writer-table-row-above'),pick('writer-table-column-left')]},
      {label:'writerMergeCells',rows:[pick('writer-table-merge-rows','writer-table-merge-columns'),pick('writer-table-merge','writer-table-split-cell')]},
      {label:'ribbonTableFormat',rows:[pick('writer-table-width','writer-table-total-width','writer-table-distribute'),pick('writer-table-border','writer-table-padding','writer-table-delete')]},
      {label:'ribbonPictures',rows:[pick('writer-insert-image','writer-insert-inline-image'),pick('writer-native-image-remove','writer-image-own-paragraph')]},
      {label:'ribbonArrange',rows:[pick('writer-native-image-width','writer-native-image-height'),pick('writer-image-fit','writer-image-original','writer-picture-wrap')]},
      {label:'ribbonBreaks',rows:[pick('writer-split','writer-section-break')]}
    ]},
    {id:'layout',label:'ribbonLayout',groups:[
      {label:'ribbonPageSetup',rows:[pick('writer-section','writer-paper','writer-orientation'),pick('writer-page-width','writer-page-height','writer-apply-page')]},
      {label:'ribbonMargins',rows:[pick('writer-margin-preset','writer-all-sections'),pick('writer-margin-top','writer-margin-bottom'),pick('writer-margin-left','writer-margin-right')]},
      {label:'writerRunningStories',rows:[pick('writer-running-stories')]},
      {label:'ribbonIndent',rows:[pick('writer-indent','writer-rightIndent'),pick('writer-firstLineIndent')]},
      {label:'ribbonSpacing',rows:[pick('writer-spaceBefore','writer-spaceAfter'),pick('writer-lineHeight','writer-contextual-spacing')]},
      {label:'ribbonBreaks',rows:[pick('writer-keep-next','writer-keep-lines'),pick('writer-widow-control','writer-page-break-before')]}
    ]},
    {id:'format',label:'ribbonFormat',groups:[
      {label:'ribbonTypography',rows:[pick('writer-font-grow','writer-font-shrink','writer-highlight'),pick('writer-character-spacing','writer-kerning-threshold'),pick('writer-text-language')]},
      {label:'writerLineSpacing',rows:[pick('writer-custom-spacing-mode','writer-custom-spacing-value'),pick('writer-custom-spacing-apply')]},
      {label:'ribbonBorders',rows:[pick('writer-bottom-rule','writer-rule-color'),pick('writer-rule-width','writer-rule-space')]},
      {label:'ribbonNumbering',rows:[pick('writer-list-start','writer-list-restart')]}
    ]},
    {id:'view',label:'ribbonView',groups:[{label:'ribbonDocumentView',rows:[[pageEdit,continuousToggle]]},{label:'writerWordCount',rows:[[button(t('writerWordCount'),showStatistics,'writer-word-count')]]}]}
  ],()=>!host.composing());
  // Any non-ribbon invisible resource controls remain attached (datalist and file picker).
  for(const container of [controls,properties,tableBar,pictureBar,pageBarControls,metricsBar]){
    for(const element of [...container.children])if(element.matches('datalist,input[type=file]'))root.append(element);
    // Every remaining action is a real control; keep unclassified controls accessible.
    if(container.childElementCount){container.classList.add('ribbon-unclassified');}else container.remove();
  }
  root.append(statusBar);syncControls();const firstLayout=pageMode?0:requestAnimationFrame(updateLayout);
  registerWorkspaceCleanup(root,()=>{if(firstLayout)cancelAnimationFrame(firstLayout);if(timer!==undefined)clearTimeout(timer);for(const image of decodedImages.values()){image.onload=null;image.onerror=null;}decodedImages.clear();});return root;
}
