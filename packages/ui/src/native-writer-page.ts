// SPDX-License-Identifier: MIT
/** Page editing is a projection of the immutable model and page layout.
 * The small native textarea is only an IME/clipboard input bridge at the
 * actual caret; neither DOM mutations nor the rendered page are source data.
 */
import {bundledFontFamily} from '@office-ex/pdf';
import {assert,OfficeError,EMU_PER_CSS_PIXEL,EMU_PER_POINT,EMU_PER_TWIP} from '@office-ex/contracts';
import {paragraphBoundaries,inlineText,resolveTextStyle,type DeepReadonly,type WriterDocument,type Paragraph,type TextStyle,type DocumentSnapshot} from '@office-ex/core';
import {locateParagraph,resolveWriterRange,typingTemplate,replaceWriterRange,replaceParagraphRange,formatWriterRange,setParagraphAlignment,writerOutline,copyWriterFragment,pasteWriterFragment,resizeTableColumn,hasMergedTableCells,WRITER_CLIPBOARD_TYPE,type WriterRange,type WriterPoint} from '@office-ex/writer';
import {WriterPaginationEngine,hitTestWriterPage,writerCaretBox,writerSelectionBoxes,type WriterLayout,type WriterLine} from '@office-ex/render';
import {CanvasFontMetrics} from './font-metrics.js';
import {BrowserParagraphShaper} from './native-writer-shaper.js';
import {writerParagraphRule,writerListMarker} from './writer-paragraph-decoration.js';
import type {WriterHost,WriterViewState} from './writer-workspace.js';
import {createPanelSplitter,panelWidth} from './panel-splitter.js';
import {decorateOfficeButton} from './office-ribbon.js';
import {contextMenuShortcut,contextAnchor} from './office-context-menu.js';
import {registerWorkspaceCleanup} from './workspace-lifecycle.js';

const PX=EMU_PER_CSS_PIXEL,css=(n:number)=>n/PX+'px';
export interface NativePageCache{shaper:BrowserParagraphShaper;engine:WriterPaginationEngine;metrics:CanvasFontMetrics}
const node=<K extends keyof HTMLElementTagNameMap>(tag:K,text='',className?:string):HTMLElementTagNameMap[K]=>{const n=document.createElement(tag);n.textContent=text;if(className)n.className=className;return n;};
function doc(snapshot:DocumentSnapshot):DeepReadonly<WriterDocument>{assert(snapshot.document.kind==='writer','invalid','Expected Writer');return snapshot.document;}
function firstPoint(model:DeepReadonly<WriterDocument>):WriterPoint|undefined{
  for(const section of model.sections)for(const block of section.blocks){
    if(block.type==='paragraph')return {paragraphId:block.id,offset:0};
    if(block.type==='table')for(const row of block.rows)for(const cell of row.cells)for(const p of cell.blocks)if(p.type==='paragraph')return {paragraphId:p.id,offset:0};
  }
  return undefined;
}
function collapsed(range:WriterRange):boolean{return range.anchor.paragraphId===range.focus.paragraphId&&range.anchor.offset===range.focus.offset;}
function color(style:DeepReadonly<TextStyle>):string{const c=style.color;return c?.kind==='rgba'?'rgba('+[c.red,c.green,c.blue,c.alpha/255].join(',')+')':'#20242c';}
function at(element:HTMLElement,x:number,y:number,width?:number,height?:number):void{element.style.position='absolute';element.style.left=css(x);element.style.top=css(y);if(width!==undefined)element.style.width=css(width);if(height!==undefined)element.style.height=css(height);}
export interface NativeWriterController {getRange():WriterRange|undefined;setRange(value:WriterRange,focus?:boolean):void;refresh(focus?:boolean):void;getTypingStyle():TextStyle|undefined;setTypingStyle(style:TextStyle):void}
export function nativeWriterPage(host:WriterHost,state:WriterViewState,external?:{ready(controller:NativeWriterController):void;selection():void;context?(anchor:HTMLElement,position:{x:number;y:number}):void;tableTab?(backward:boolean):boolean;brush?(range:WriterRange):void;cancelBrush?():boolean}):HTMLElement{
  const root=node('section','','writer-native-workspace'),toolbar=node('div','','writer-controls'),pagebar=node('div','','writer-pagebar'),viewport=node('div','','writer-native-viewport'),paper=node('div','','writer-native-paper'),info=node('p','','muted writer-native-info');
  const workbench=node('div','','writer-page-workbench'),rail=node('nav','','writer-page-rail'),railHeader=node('div',host.t('ribbonPages'),'writer-page-rail-title'),pageList=node('div','','writer-page-list'),pageWrap=node('div','','writer-page-wrap'),ruler=node('div','','writer-ruler'),sheetWrap=node('div','','writer-paper-wrap');
  rail.setAttribute('aria-label',host.t('ribbonPages'));rail.append(railHeader,pageList);pageWrap.append(ruler,sheetWrap);sheetWrap.append(paper);viewport.append(pageWrap);workbench.classList.add('resizable-writer');let railWidth=panelWidth('writer-rail',122,96,360);
  const layoutPanels=()=>workbench.style.setProperty('--writer-rail-width',Math.min(railWidth,Math.max(96,(workbench.clientWidth||window.innerWidth)-300))+'px');
  const splitter=createPanelSplitter({key:'writer-rail',label:host.t('ribbonPages'),side:'start',panel:rail,width:()=>railWidth,setWidth:v=>{railWidth=v;layoutPanels();},limits:()=>({min:96,max:Math.max(96,Math.min(360,(workbench.clientWidth||window.innerWidth)-300))})});
  workbench.append(rail,splitter,viewport);layoutPanels();
  let railRevision=-1,outlineRevision=-1,thumbnailPaints=0;
  const pageThumbs=new Map<number,{button:HTMLButtonElement;canvas:HTMLCanvasElement;number:HTMLElement;page:DeepReadonly<WriterLayout>['pages'][number]}>(),outlineItems=new Map<string,HTMLButtonElement>();
  paper.id='writer-native-page';paper.setAttribute('aria-label',host.t('writerPagePreview'));paper.dir='ltr';
  const input=node('textarea','','writer-native-input');input.id='writer-page-input';input.setAttribute('aria-label',host.t('writerPageEdit'));input.autocomplete='off';input.spellcheck=false;input.rows=1;input.dir='auto';
  const overlays=node('div','','writer-native-overlays');overlays.setAttribute('aria-hidden','true');
  const cache=state.nativeCache??={shaper:new BrowserParagraphShaper(),engine:new WriterPaginationEngine(),metrics:new CanvasFontMetrics()};
  let layout:DeepReadonly<WriterLayout>|undefined,range=state.pageRange,preferredX:number|undefined,composition:{range:WriterRange;revision:number}|undefined,dragging=false,refreshing=false;
  let revision=-1;
  let resizeGesture:{pointerId:number;revision:number;tableId:string;column:number;width:number;start:number;x:number;scale:number;delta:number;guide:HTMLElement}|undefined;
  const t=host.t;
  const button=(key:Parameters<typeof t>[0],id:string,fn:()=>void)=>{const b=node('button',t(key));b.id=id;b.type='button';b.onmousedown=e=>e.preventDefault();b.onclick=()=>safe(fn);return b;};
  const safe=(fn:()=>void)=>{try{fn();}catch(error){host.error(error);}};
  function normalize():void{
    try{if(range){resolveWriterRange(host.snapshot(),range);return;}}catch{/* stale selection after undo */}
    const first=firstPoint(doc(host.snapshot()));range=first?{anchor:first,focus:first}:undefined;
  }
  function pending():TextStyle|undefined{
    const item=state.typingFormat;
    if(!item)return undefined;
    if(!range||!collapsed(range)||item.revision!==host.snapshot().revision||item.point.paragraphId!==range.focus.paragraphId||item.point.offset!==range.focus.offset){
      state.typingFormat=undefined;return undefined;
    }
    return item.style;
  }
  function setTypingStyle(style:TextStyle):void{
    if(!range||!collapsed(range)||host.composing())return;
    const previous=pending()??{},next={...previous,...style};
    if(style.underline!==undefined&&style.writerUnderlineStyle===undefined)delete next.writerUnderlineStyle;
    if(style.fontFamily!==undefined)for(const key of ['fontAscii','fontHighAnsi','fontEastAsia','fontComplex'] as const)if(style[key]===undefined)delete next[key];
    typingTemplate(undefined,next); // validate without creating document state
    state.typingFormat={point:{...range.focus},revision:host.snapshot().revision,style:next};
    highlight();if(!input.hidden)input.focus({preventScroll:true});
  }
  function store():void{
    pending();state.pageRange=range;
    if(range){state.paragraphId=range.focus.paragraphId;state.start=range.anchor.paragraphId===range.focus.paragraphId?Math.min(range.anchor.offset,range.focus.offset):range.focus.offset;state.end=range.anchor.paragraphId===range.focus.paragraphId?Math.max(range.anchor.offset,range.focus.offset):range.focus.offset;}
  }
  function move(point:WriterPoint,extend=false,follow=true,x?:number):void{
    const candidate={anchor:extend&&range?range.anchor:point,focus:point};
    resolveWriterRange(host.snapshot(),candidate);state.typingFormat=undefined;range=candidate;preferredX=x;store();
    if(follow&&layout){const c=writerCaretBox(layout,point,state.pageIndex,x);if(c&&c.pageIndex!==state.pageIndex){state.pageIndex=c.pageIndex;draw();return;}}
    highlight();
  }
  function caretStyle():DeepReadonly<TextStyle>{
    const d=doc(host.snapshot());if(!range)return d.defaultTextStyle;
    const p=locateParagraph(host.snapshot(),range.focus.paragraphId).paragraph,named=p.styleId??d.defaultParagraphStyleId,base=resolveTextStyle(d.defaultTextStyle,d.styles,named?[named]:[],p.style??{}).style;let cursor=0;
    const patch=pending();
    for(const run of p.runs){const end=cursor+inlineText(run).length;if(run.type==='text'&&range.focus.offset<=end){const template=typingTemplate(run,patch);return resolveTextStyle(base,d.styles,template?.styleId?[template.styleId]:[],template?.style??{}).style;}cursor=end;}
    return resolveTextStyle(base,d.styles,[],patch??{}).style;
  }
  function highlight():void{
    if(!layout||layout.revision!==host.snapshot().revision||!paper.isConnected)return;
    overlays.replaceChildren();
    if(!range){input.hidden=true;external?.selection();return;}
    const caret=writerCaretBox(layout,range.focus,state.pageIndex,preferredX);
    if(!collapsed(range)){
      for(const seg of resolveWriterRange(host.snapshot(),range).segments)for(const rect of writerSelectionBoxes(layout,seg.paragraphId,seg.start,seg.end))if(rect.pageIndex===state.pageIndex){
        const box=node('div','','writer-native-selection');at(box,rect.x,rect.y,Math.max(rect.width,PX),rect.height);overlays.append(box);
      }
    }else if(caret?.pageIndex===state.pageIndex){
      const mark=node('div','','writer-native-caret');at(mark,caret.x,caret.y,Math.round(1.5*PX),caret.height);overlays.append(mark);
    }
    if(caret?.pageIndex===state.pageIndex){
      const style=caretStyle();at(input,caret.x,caret.y,Math.max(1,style.fontSize??152400),caret.height);
      input.style.fontFamily=bundledFontFamily(style.fontFamily,style.language);input.style.fontSize=css(style.fontSize??152400);input.style.color=color(style);input.dir=style.paragraphDirection??'auto';
      input.hidden=false;
    }else input.hidden=true;
    if(!composition){
      const style=caretStyle();
      if(document.activeElement!==size)size.value=String((style.fontSize??152400)/EMU_PER_POINT);
      if(document.activeElement!==family)family.value=style.fontFamily??'sans-serif';
    }
    markNavigation(outlineList,b=>b.dataset.headingId===range?.focus.paragraphId);
    external?.selection();
  }
  const exit=button('writerExitPageEdit','writer-exit-page-edit',()=>{
    if(host.composing())return;state.pageMode=false;state.focus=true;store();host.render();
  });
  const outlineList=node('div','','writer-outline-list');outlineList.id='writer-outline-list';pageList.id='writer-page-list';
  const pagesButton=button('ribbonPages','writer-pages-toggle',()=>{state.navigationMode='pages';drawRail();});
  const headingsButton=button('writerOutline','writer-outline-toggle',()=>{state.navigationMode='outline';drawRail();});
  const navTabs=node('div','','writer-navigation-tabs');navTabs.setAttribute('role','tablist');navTabs.setAttribute('aria-label',t('ribbonPages'));
  for(const [b,list]of [[pagesButton,pageList],[headingsButton,outlineList]] as const){b.setAttribute('role','tab');b.setAttribute('aria-controls',list.id);list.setAttribute('role','tabpanel');list.setAttribute('aria-labelledby',b.id);}
  navTabs.onkeydown=e=>{if(e.isComposing||host.composing()||!['ArrowLeft','ArrowRight','Home','End'].includes(e.key))return;e.preventDefault();const target=e.key==='Home'?pagesButton:e.key==='End'?headingsButton:document.activeElement===pagesButton?headingsButton:pagesButton;target.click();target.focus({preventScroll:true});};
  navTabs.append(pagesButton,headingsButton);railHeader.append(navTabs);rail.append(outlineList);
  function markNavigation(list:HTMLElement,current:(b:HTMLButtonElement)=>boolean):void{
    const items=Array.from(list.querySelectorAll<HTMLButtonElement>('button')),focused=items.indexOf(document.activeElement as HTMLButtonElement),selected=items.findIndex(current);
    const tabbable=focused>=0?focused:Math.max(0,selected);
    items.forEach((b,i)=>{b.setAttribute('aria-current',String(current(b)));b.tabIndex=i===tabbable?0:-1;});
  }
  for(const list of [pageList,outlineList])list.onkeydown=e=>{
    if(e.isComposing||host.composing()||e.altKey||e.ctrlKey||e.metaKey||!['ArrowUp','ArrowDown','Home','End'].includes(e.key))return;
    const items=Array.from(list.querySelectorAll<HTMLButtonElement>('button')),index=items.indexOf(document.activeElement as HTMLButtonElement);if(index<0)return;
    e.preventDefault();const next=e.key==='Home'?0:e.key==='End'?items.length-1:Math.min(items.length-1,Math.max(0,index+(e.key==='ArrowDown'?1:-1)));
    items.forEach((b,i)=>b.tabIndex=i===next?0:-1);items[next]?.focus({preventScroll:true});items[next]?.scrollIntoView({block:'nearest'});
  };
  function goPage(index:number):void{
    if(!layout||composition||host.composing())return;
    assert(Number.isSafeInteger(index)&&index>=0&&index<layout.pages.length,'invalid','Page number outside document');
    state.typingFormat=undefined;state.pageIndex=index;const first=layout.pages[index]!.lines[0];
    if(first){const point={paragraphId:first.paragraphId,offset:first.start};range={anchor:point,focus:point};preferredX=undefined;store();}
    else{range=undefined;state.pageRange=undefined;state.paragraphId=undefined;state.start=state.end=0;}
    viewport.scrollTop=0;draw();if(!input.hidden)input.focus({preventScroll:true});
  }
  const previous=button('writerPreviousPage','writer-native-previous',()=>{if(layout&&state.pageIndex>0)goPage(state.pageIndex-1);});
  const next=button('writerNextPage','writer-native-next',()=>{if(layout&&state.pageIndex+1<layout.pages.length)goPage(state.pageIndex+1);});
  const pageNumber=node('span');
  const zoomLabel=node('span','100%','writer-page-zoom-value');
  let actualZoom=1;
  const zoomOut=button('menuZoomOut','writer-zoom-out',()=>{state.pageZoom=Math.max(.25,actualZoom/1.25);applyZoom();});
  const zoomIn=button('menuZoomIn','writer-zoom-in',()=>{state.pageZoom=Math.min(2,actualZoom*1.25);applyZoom();});
  const zoomFit=button('menuResetZoom','writer-zoom-fit',()=>{state.pageZoom=undefined;applyZoom();});
  for(const [b,key] of [[previous,'leftArrow'],[next,'rightArrow'],[zoomOut,'zoomOut'],[zoomIn,'zoomIn'],[zoomFit,'fit']] as const)decorateOfficeButton(b,key,true);
  const pageJump=node('input');pageJump.type='number';pageJump.min='1';pageJump.step='1';pageJump.id='writer-go-page';pageJump.setAttribute('aria-label',t('writerGoPage'));
  const jump=button('writerGoPage','writer-go-page-apply',()=>goPage(pageJump.valueAsNumber-1));pageJump.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();jump.click();}};
  const navigation=node('div','','writer-page-navigation');navigation.append(previous,pageNumber,next,pageJump,jump);
  const zooms=node('div','','writer-page-navigation');zooms.append(zoomOut,zoomFit,zoomIn,zoomLabel);
  pagebar.append(navigation,info,zooms);
  toolbar.append(exit);
  function selectedFormat(style:TextStyle):void{
    if(!range||collapsed(range)||host.composing())return;
    if(host.execute(formatWriterRange(host.snapshot(),range,style,crypto.randomUUID())))refresh(true);
  }
  for(const [key,label] of [['bold','writerBold'],['italic','writerItalic'],['underline','writerUnderline']] as const){
    toolbar.append(button(label,'writer-page-'+key,()=>{
      if(!range||collapsed(range))return;
      const model=doc(host.snapshot());let all=true,count=0;
      for(const seg of resolveWriterRange(host.snapshot(),range).segments){
        const p=seg.paragraph,named=p.styleId??model.defaultParagraphStyleId,base=resolveTextStyle(model.defaultTextStyle,model.styles,named?[named]:[],p.style??{}).style;
        let at=0;for(const run of p.runs){const end=at+inlineText(run).length;if(run.type==='text'&&at<seg.end&&end>seg.start){count++;all=all&&resolveTextStyle(base,model.styles,run.styleId?[run.styleId]:[],run.style??{}).style[key]===true;}at=end;}
      }
      if(count)selectedFormat({[key]:!all});
    }));
  }
  const field=(key:Parameters<typeof t>[0],id:string,type:string)=>{const label=node('label','','writer-format-field'),input=node('input');input.type=type;input.id=id;label.append(node('span',t(key)),input);toolbar.append(label);return input;};
  const family=field('writerFontFamily','writer-page-font','text');family.maxLength=512;family.onchange=()=>safe(()=>selectedFormat({fontFamily:family.value.trim()}));
  const size=field('writerFontSize','writer-page-size','number');size.min='1';size.max='1638';size.step='0.5';size.onchange=()=>safe(()=>{const n=size.valueAsNumber;assert(Number.isFinite(n)&&n>=1&&n<=1638&&Number.isInteger(n*2),'invalid','Invalid font size');selectedFormat({fontSize:n*EMU_PER_POINT});});
  for(const [align,label] of [['start','writerAlignLeft'],['center','writerAlignCenter'],['end','writerAlignRight']] as const)toolbar.append(button(label,'writer-page-align-'+align,()=>{if(range&&!host.composing()&&host.execute(setParagraphAlignment(host.snapshot(),range.focus.paragraphId,align)))refresh(true);}));
  function applyZoom():void{
    if(!layout)return;const page=layout.pages[state.pageIndex]!,width=page.width/PX,height=page.height/PX;
    const scale=state.pageZoom??Math.min(1,Math.max(.25,(viewport.clientWidth-64)/width));
    actualZoom=scale;sheetWrap.style.width=width*scale+'px';sheetWrap.style.height=height*scale+'px';paper.style.transform='scale('+scale+')';
    ruler.style.width=width*scale+'px';ruler.style.setProperty('--ruler-tick',Math.max(3,96/8*scale)+'px');
    ruler.replaceChildren();for(let inch=0;inch<=Math.floor(width/96);inch++){const mark=node('span',host.number(inch));mark.style.left=inch*96*scale+'px';ruler.append(mark);}
    zoomLabel.textContent=host.number(Math.round(scale*100))+'%';
  }
  function drawRail():void{
    if(!layout)return;
    if(railRevision!==layout.revision||pageList.childElementCount!==layout.pages.length){
      railRevision=layout.revision;
      for(const [i,p] of layout.pages.entries()){
        let entry=pageThumbs.get(i);
        if(!entry){
          const button=node('button','','writer-page-thumb');button.type='button';button.dataset.writerPage=String(i);
          const canvas=node('canvas');canvas.setAttribute('aria-hidden','true');const number=node('span');button.append(canvas,number);button.onclick=()=>safe(()=>goPage(i));
          entry={button,canvas,number,page:p};pageThumbs.set(i,entry);paintThumb(entry,p);
        }else if(entry.page!==p)paintThumb(entry,p);
        entry.button.setAttribute('aria-label',t('writerPageNumber',{current:host.number(i+1),total:host.number(layout.pages.length)}));entry.number.textContent=host.number(i+1);
        if(pageList.children[i]!==entry.button)pageList.insertBefore(entry.button,pageList.children[i]??null);
      }
      for(const [i,entry]of pageThumbs)if(i>=layout.pages.length){entry.button.remove();pageThumbs.delete(i);}
    }
    markNavigation(pageList,b=>Number(b.dataset.writerPage)===state.pageIndex);
    const showOutline=state.navigationMode==='outline';pageList.hidden=showOutline;outlineList.hidden=!showOutline;
    for(const [b,selected]of [[pagesButton,!showOutline],[headingsButton,showOutline]] as const){b.setAttribute('aria-selected',String(selected));b.setAttribute('aria-pressed',String(selected));b.tabIndex=selected?0:-1;}
    if(showOutline&&outlineRevision!==layout.revision){
      outlineRevision=layout.revision;const present=new Set<string>();
      for(const [i,heading] of writerOutline(host.snapshot()).entries()){
        present.add(heading.paragraphId);let b=outlineItems.get(heading.paragraphId);
        if(!b){b=node('button','','writer-outline-item');b.type='button';b.dataset.headingId=heading.paragraphId;const id=heading.paragraphId;
          b.onclick=()=>safe(()=>{if(composition||host.composing())return;const point={paragraphId:id,offset:0};move(point,false,true);viewport.scrollTop=0;input.focus({preventScroll:true});input.scrollIntoView({block:'nearest',inline:'nearest'});});outlineItems.set(id,b);}
        b.textContent=heading.text||t('writerHeading',{level:host.number(heading.level)});b.title=heading.text;b.style.paddingInlineStart=(6+Math.min(heading.level-1,8)*8)+'px';
        if(outlineList.children[i]!==b)outlineList.insertBefore(b,outlineList.children[i]??null);
      }
      for(const [id,b]of outlineItems)if(!present.has(id)){b.remove();outlineItems.delete(id);}
      outlineList.querySelector('p')?.remove();if(!present.size)outlineList.append(node('p',t('writerNoHeadings'),'muted'));
    }
    markNavigation(outlineList,b=>b.dataset.headingId===range?.focus.paragraphId);
  }
  function paintThumb(entry:{canvas:HTMLCanvasElement;page:DeepReadonly<WriterLayout>['pages'][number]},p:DeepReadonly<WriterLayout>['pages'][number]):void{
    entry.page=p;const mini=entry.canvas;mini.width=84;mini.height=Math.min(180,Math.max(22,Math.round(84*p.height/p.width)));const ctx=mini.getContext('2d');
    if(ctx){ctx.fillStyle='#fff';ctx.fillRect(0,0,mini.width,mini.height);ctx.fillStyle='#9eacc0';const sx=mini.width/p.width,sy=mini.height/p.height;
      for(const l of p.lines)if(l.width)ctx.fillRect(l.x*sx,l.y*sy,Math.max(1,l.width*sx),Math.max(1,Math.min(2,l.height*sy*.45)));
      for(const story of p.runningStories??[])ctx.fillRect(story.x*sx,story.y*sy,Math.max(1,story.width*sx*.3),Math.max(1,Math.min(2,story.height*sy*.45)));
      ctx.fillStyle='#c2cbd6';for(const img of p.images)ctx.fillRect(img.x*sx,img.y*sy,img.width*sx,img.height*sy);}
    root.dataset.thumbnailPaints=String(++thumbnailPaints);
  }
  function draw():void{
    if(!layout||!root.isConnected||layout.revision!==host.snapshot().revision)return;
    const model=doc(host.snapshot());state.pageIndex=Math.max(0,Math.min(layout.pages.length-1,state.pageIndex));const page=layout.pages[state.pageIndex]!;
    paper.style.width=css(page.width);paper.style.height=css(page.height);
    const content:HTMLElement[]=[];
    for(const cell of page.tableCells){
      const border=node('div','','writer-native-cell');at(border,cell.x,cell.y,cell.width,cell.height);
      if(cell.border){border.style.border=css(cell.border.width)+' solid '+color({color:cell.border.color});}content.push(border);
      const table=model.sections.flatMap(s=>s.blocks).find(b=>b.id===cell.tableId);
      if(table?.type==='table'&&!hasMergedTableCells(table)&&!table.nativeTable?.preferredWidths){
        const row=table.rows.find(r=>r.id===cell.rowId),col=row?.cells.findIndex(c=>c.id===cell.cellId)??-1;
        if(col>=0&&col<table.columnWidths.length-1){
          const grip=node('div','','writer-column-grip');grip.dataset.tableId=table.id;grip.dataset.column=String(col);grip.dataset.boundary=String(cell.x+cell.width);
          grip.title=t('writerDragColumn');grip.setAttribute('aria-hidden','true');at(grip,cell.x+cell.width-3*PX,cell.y,6*PX,cell.height);content.push(grip);
        }
      }
    }
    // Recreate full native paragraph projection and clip exactly at the
    // measured line boundaries. A slice never reshapes only the selected
    // substring: paragraph context, joining and bidi order remain identical.
    const slices=new Map<string,DeepReadonly<WriterLine>[]>();
    for(const line of page.lines){if(!line.native)continue;const list=slices.get(line.paragraphId)??[];list.push(line);slices.set(line.paragraphId,list);}
    for(const [id,lines] of slices){
      lines.sort((a,b)=>a.y-b.y);const p=locateParagraph(host.snapshot(),id).paragraph;
      let i=0;
      while(i<lines.length){
        const a=lines[i]!,native=a.native!;let j=i+1;
        while(j<lines.length&&lines[j]!.native!.originX===native.originX&&Math.abs(lines[j]!.y-(lines[j-1]!.y+lines[j-1]!.height))<=1&&Math.abs(lines[j]!.native!.sourceTop-(lines[j-1]!.native!.sourceTop+lines[j-1]!.height))<=1)j++;
        const last=lines[j-1]!,clip=node('div','','writer-native-slice');at(clip,native.originX,a.y,native.boxWidth,last.y+(last.contentHeight??last.height)-a.y);
        clip.style.overflow='hidden';const projection=cache.shaper.render(model,p,native.paragraphWidth);projection.style.position='absolute';projection.style.top=css(-native.sourceTop);projection.style.left='0';clip.append(projection);content.push(clip);i=j;
      }
    }
    for(const line of page.lines){const rule=writerParagraphRule(line);if(rule)content.push(rule);const marker=writerListMarker(line);if(marker)content.push(marker);}
    for(const story of page.runningStories??[]){
      const clip=node('div','','writer-native-running-story');clip.dataset.story=story.kind;clip.dataset.storyId=story.storyId;clip.dataset.storyVariant=story.variant??'default';clip.dataset.storyParagraph=String(story.paragraphIndex??0);
      at(clip,story.x,story.y,story.width,story.height);clip.style.overflow='hidden';
      clip.append(cache.shaper.render(model,story.paragraph,story.paragraphWidth));content.push(clip);
    }
    const grips=content.filter(n=>n.classList.contains('writer-column-grip'));
    paper.replaceChildren(...content.filter(n=>!n.classList.contains('writer-column-grip')),overlays,input,...grips);
    pageNumber.textContent=t('writerPageNumber',{current:host.number(state.pageIndex+1),total:host.number(layout.pages.length)});
    previous.disabled=state.pageIndex===0;next.disabled=state.pageIndex===layout.pages.length-1;pageJump.max=String(layout.pages.length);pageJump.value=String(state.pageIndex+1);
    paper.hidden=false;applyZoom();drawRail();root.dataset.pages=String(layout.pages.length);root.dataset.measured=String(cache.shaper.measurements);root.dataset.reused=String(cache.engine.stats.pagesReused);root.dataset.revision=String(revision);
    info.textContent=t('writerNativePageNote');if(layout.warnings.some(w=>w!=='writer.native-browser-line-metrics'&&w!=='writer.table-row-pagination'))info.textContent+=' '+t('writerLayoutLimits');
    highlight();
  }
  function refresh(focus=false):void{
    if(refreshing||!root.isConnected||host.composing())return;refreshing=true;
    try{
      const snapshot=host.snapshot();normalize();store();
      layout=cache.engine.layout(snapshot,cache.metrics,{paragraphShaper:cache.shaper,maxPages:100,maxClusters:20000});revision=snapshot.revision;
      if(range){const caret=writerCaretBox(layout,range.focus,state.pageIndex,preferredX);if(caret)state.pageIndex=caret.pageIndex;}
      draw();if(focus&&!input.hidden)input.focus({preventScroll:true});
    }catch(error){layout=undefined;paper.hidden=true;info.textContent=t('writerPreviewUnavailable');host.error(error);}
    finally{refreshing=false;}
  }
  function replace(text:string,soft=false):void{
    if(!range)return;
    const snapshot=host.snapshot();
    if(text&&collapsed(range)&&range.focus.offset===0){
      const p=locateParagraph(snapshot,range.focus.paragraphId).paragraph;
      if(p.runs[0]?.type==='image'&&p.runs[0].writerFloat){const point={paragraphId:p.id,offset:1};range={anchor:point,focus:point};}
    }
    const resolved=resolveWriterRange(snapshot,range),style=text?pending():undefined;
    const keep=(point:WriterPoint)=>{
      range={anchor:point,focus:point};state.typingFormat=style?{point:{...point},revision:host.snapshot().revision,style}:undefined;preferredX=undefined;refresh(true);
    };
    if(soft){
      assert(resolved.first.block===resolved.last.block,'unsupported','Soft break requires one paragraph');
      if(host.execute(replaceParagraphRange(snapshot,resolved.first.paragraph.id,resolved.start,resolved.end,'\n',crypto.randomUUID(),style)))keep({paragraphId:resolved.first.paragraph.id,offset:resolved.start+1});return;
    }
    const result=replaceWriterRange(snapshot,range,text,crypto.randomUUID(),style);
    if(host.execute(result.command))keep(result.caret);
  }
  function erase(direction:'left'|'right'):void{
    if(!range)return;if(!collapsed(range)){replace('');return;}
    const loc=locateParagraph(host.snapshot(),range.focus.paragraphId),offset=range.focus.offset,bounds=paragraphBoundaries(loc.paragraph),i=bounds.indexOf(offset);
    assert(i>=0,'invalid','Invalid caret');const adjacent=direction==='left'?bounds[i-1]:bounds[i+1];
    let other:WriterPoint|undefined;
    if(adjacent!==undefined)other={paragraphId:loc.paragraph.id,offset:adjacent};
    else{
      const block=loc.siblings[loc.block+(direction==='left'?-1:1)];
      if(block?.type==='paragraph')other={paragraphId:block.id,offset:direction==='left'?paragraphBoundaries(block).at(-1)!:0};
    }
    if(other){range={anchor:range.focus,focus:other};replace('');}
  }
  function moveVisual(key:string,extend:boolean):void{
    if(!range||!layout)return;
    const position=range.focus,box=writerCaretBox(layout,position,state.pageIndex,preferredX);
    if(!box)return;
    const page=layout.pages[box.pageIndex]!;
    const current=page.lines.find(l=>l.paragraphId===position.paragraphId&&l.y===box.y&&l.carets.some(c=>c.offset===position.offset));
    if(!current)return;
    let point:WriterPoint|undefined,x:number|undefined;
    if(key==='ArrowLeft'||key==='ArrowRight'||key==='Home'||key==='End'){
      const sorted=[...current.carets].sort((a,b)=>a.x-b.x||a.offset-b.offset);
      const here=sorted.reduce((best,c,i)=>c.offset===position.offset&&Math.abs(c.x-box.x)<Math.abs((sorted[best]?.x??Infinity)-box.x)?i:best,sorted.findIndex(c=>c.offset===position.offset));
      let target=key==='Home'?sorted[0]:key==='End'?sorted.at(-1):sorted[here+(key==='ArrowLeft'?-1:1)];
      if(target){point={paragraphId:current.paragraphId,offset:target.offset};x=target.x;}
      else{
        const loc=locateParagraph(host.snapshot(),position.paragraphId),bounds=paragraphBoundaries(loc.paragraph),index=bounds.indexOf(position.offset),n=bounds[index+(key==='ArrowLeft'?-1:1)];
        if(n!==undefined)point={paragraphId:position.paragraphId,offset:n};
        else{const block=loc.siblings[loc.block+(key==='ArrowLeft'?-1:1)];if(block?.type==='paragraph')point={paragraphId:block.id,offset:key==='ArrowLeft'?paragraphBoundaries(block).at(-1)!:0};}
      }
    }else{
      const all=layout.pages.flatMap((p,pageIndex)=>p.lines.map(line=>({line,pageIndex})));
      const index=all.findIndex(v=>v.pageIndex===box.pageIndex&&v.line===current),step=key==='ArrowUp'?-1:1;
      for(let i=index+step;i>=0&&i<all.length;i+=step){
        const target=all[i]!;if(target.pageIndex===box.pageIndex&&target.line.y===current.y)continue;
        const c=target.line.carets.reduce((best,c)=>Math.abs(c.x-box.x)<Math.abs(best.x-box.x)?c:best,target.line.carets[0]!);
        point={paragraphId:target.line.paragraphId,offset:c.offset};x=c.x;break;
      }
    }
    if(point)move(point,extend,true,x);
  }
  function pointAt(event:PointerEvent|MouseEvent):{point:WriterPoint;x:number}|undefined{
    if(!layout||layout.revision!==host.snapshot().revision)return;
    const p=layout.pages[state.pageIndex]!,rect=paper.getBoundingClientRect(),x=(event.clientX-rect.left)/rect.width*p.width,y=(event.clientY-rect.top)/rect.height*p.height;
    const point=hitTestWriterPage(layout,state.pageIndex,{x,y});return point?{point,x}:undefined;
  }
  paper.onpointerdown=event=>{
    if(event.button!==0||host.composing())return;
    event.preventDefault();safe(()=>{
      const grip=(event.target as HTMLElement).closest<HTMLElement>('.writer-column-grip');
      if(grip&&layout&&external&&!host.composing()){
        const table=doc(host.snapshot()).sections.flatMap(s=>s.blocks).find(b=>b.id===grip.dataset.tableId),column=Number(grip.dataset.column);
        if(table?.type==='table'&&column>=0&&column<table.columnWidths.length-1){
          external.cancelBrush?.();const x=Number(grip.dataset.boundary),guide=node('div','','writer-column-guide');at(guide,x,0,PX,layout.pages[state.pageIndex]!.height);paper.append(guide);
          resizeGesture={pointerId:event.pointerId,revision:host.snapshot().revision,tableId:table.id,column,width:table.columnWidths[column]!,start:event.clientX,x,scale:layout.pages[state.pageIndex]!.width/paper.getBoundingClientRect().width,delta:0,guide};paper.setPointerCapture(event.pointerId);if(!input.hidden)input.focus({preventScroll:true});return;
        }
      }
      const hit=pointAt(event);if(!hit)return;move(hit.point,event.shiftKey,false,hit.x);dragging=true;paper.setPointerCapture(event.pointerId);if(!input.hidden)input.focus({preventScroll:true});});
  };
  function finishResize(commit:boolean):void{
    const g=resizeGesture;if(!g)return;resizeGesture=undefined;g.guide.remove();if(paper.hasPointerCapture(g.pointerId))paper.releasePointerCapture(g.pointerId);
    if(commit&&g.delta&&g.revision===host.snapshot().revision)safe(()=>{if(host.execute(resizeTableColumn(host.snapshot(),g.tableId,g.column,g.width+g.delta)))refresh(true);});
  }
  paper.onpointermove=event=>{
    if(resizeGesture&&resizeGesture.pointerId===event.pointerId){
      const g=resizeGesture;g.delta=Math.round((event.clientX-g.start)*g.scale/EMU_PER_TWIP)*EMU_PER_TWIP;g.guide.style.left=css(g.x+g.delta);return;
    }
    if(!dragging||host.composing())return;const hit=pointAt(event);if(hit)try{move(hit.point,true,false,hit.x);}catch{/* Structural boundary: retain the last valid selection. */}
  };
  paper.onpointerup=event=>{if(resizeGesture?.pointerId===event.pointerId){finishResize(true);return;}const selected=dragging;dragging=false;if(selected&&range&&!collapsed(range))external?.brush?.(range);};
  paper.onpointercancel=()=>{dragging=false;finishResize(false);};paper.onlostpointercapture=()=>{dragging=false;finishResize(false);};
  paper.oncontextmenu=event=>{
    if(!external?.context||host.composing())return;event.preventDefault();safe(()=>{
      const hit=event.target===input?undefined:pointAt(event);
      if(hit){
        const selected=range&&!collapsed(range)?resolveWriterRange(host.snapshot(),range).segments.some(s=>s.paragraphId===hit.point.paragraphId&&hit.point.offset>=s.start&&hit.point.offset<=s.end):false;
        if(!selected)move(hit.point,false,false,hit.x);
      }
      if(range)external.context!(input,{x:event.clientX,y:event.clientY});
    });
  };
  input.addEventListener('compositionstart',()=>{if(range){composition={range,revision:host.snapshot().revision};host.setComposing(true);input.classList.add('composing');}});
  input.addEventListener('compositionend',event=>{
    const saved=composition;composition=undefined;host.setComposing(false);input.classList.remove('composing');const text=input.value||event.data;input.value='';
    if(!saved)return;safe(()=>{assert(host.snapshot().revision===saved.revision,'conflict','Document changed during IME input');range=saved.range;if(text)replace(text);});
  });
  input.oninput=event=>{if(host.composing()||(event as InputEvent).isComposing)return;const text=input.value;input.value='';if(text)safe(()=>replace(text));};
  input.onkeydown=event=>{
    if(host.composing()||event.isComposing||event.key==='Process')return;
    if(event.key==='Escape'&&(resizeGesture||external?.cancelBrush?.())){event.preventDefault();finishResize(false);return;}
    if(contextMenuShortcut(event)&&external?.context){event.preventDefault();event.stopPropagation();external.context(input,contextAnchor(input));return;}
    if(event.ctrlKey||event.metaKey){
      if(event.key.toLowerCase()==='a'){event.preventDefault();safe(()=>{
        if(!range)return;const loc=locateParagraph(host.snapshot(),range.focus.paragraphId);
        let first=loc.block,last=loc.block;
        while(first>0&&loc.siblings[first-1]!.type==='paragraph')first--;
        while(last+1<loc.siblings.length&&loc.siblings[last+1]!.type==='paragraph')last++;
        const a=loc.siblings[first]!,b=loc.siblings[last]!;assert(a.type==='paragraph'&&b.type==='paragraph','internal','Invalid paragraph range');
        range={anchor:{paragraphId:a.id,offset:0},focus:{paragraphId:b.id,offset:paragraphBoundaries(b).at(-1)!}};store();highlight();
      });}
      return;
    }
    if(['ArrowLeft','ArrowRight','ArrowUp','ArrowDown','Home','End'].includes(event.key)){event.preventDefault();safe(()=>moveVisual(event.key,event.shiftKey));}
    else if(event.key==='Backspace'||event.key==='Delete'){event.preventDefault();safe(()=>erase(event.key==='Backspace'?'left':'right'));}
    else if(event.key==='Enter'){event.preventDefault();safe(()=>replace('\n',event.shiftKey));}
    else if(event.key==='Tab'){event.preventDefault();safe(()=>{if(!external?.tableTab?.(event.shiftKey))replace('\t');});}
  };
  for(const kind of ['copy','cut'] as const)input.addEventListener(kind,event=>{
    if(host.composing()||!range||collapsed(range))return;event.preventDefault();
    safe(()=>{const content=copyWriterFragment(host.snapshot(),range!);assert(event.clipboardData,'unsupported','Clipboard unavailable');event.clipboardData.setData('text/plain',content.plain);event.clipboardData.setData(WRITER_CLIPBOARD_TYPE,content.rich);if(kind==='cut')replace('');});
  });
  input.addEventListener('paste',event=>{
    if(host.composing()||!range)return;event.preventDefault();safe(()=>{
      const data=event.clipboardData;if(!data)return;
      const rich=data.getData(WRITER_CLIPBOARD_TYPE);
      if(rich){state.typingFormat=undefined;const r=pasteWriterFragment(host.snapshot(),range!,rich,crypto.randomUUID());if(host.execute(r.command)){range={anchor:r.caret,focus:r.caret};preferredX=undefined;refresh(true);}}
      else replace(data.getData('text/plain'));
    });
  });
  root.append(...(external?[]:[toolbar]),workbench,pagebar);
  external?.ready({getRange:()=>range,setRange(value,focus=false){state.typingFormat=undefined;range=value;preferredX=undefined;refresh(focus);},refresh,getTypingStyle:pending,setTypingStyle});
  const observer=new ResizeObserver(()=>{if(!root.isConnected){observer.disconnect();return;}layoutPanels();if(state.pageZoom===undefined)applyZoom();});observer.observe(viewport);
  const firstRefresh=requestAnimationFrame(()=>refresh(true));
  registerWorkspaceCleanup(root,()=>{observer.disconnect();cancelAnimationFrame(firstRefresh);dragging=false;finishResize(false);pageThumbs.clear();outlineItems.clear();});return root;
}

