import {validateCellEditCommand,preparePivotEdit,planLocalRtdFeed} from '@office-ex/sheets';
import { OfficeError, asFailure, EMU_PER_CSS_PIXEL, OFFICE_PRODUCT_NAME, OFFICE_EDITOR_BRANDS, officeEditorKind, officeEditorName, type DocumentKind, type Result } from '@office-ex/contracts';
import { DocumentSession, createDocument, validateDocument, isDocumentLanguageTag, type ImageResource, type DocumentCommand, type SaveTicket, type OfficeDocument } from '@office-ex/core';
import { writerWorkspace, type WriterViewState } from './writer-workspace.js';
import { sheetsWorkspace, releaseSheetCalculation, type SheetsViewState } from './sheets-workspace.js';
import { slidesWorkspace, type SlidesViewState } from './slides-workspace.js';
import { createPdfViewState, pdfWorkspace, disposePdfViewState, type PdfViewState } from './pdf-workspace.js';
import type { Inspection } from '@office-ex/format-service';
import type { DesktopBridge, OpenFileResult, PublicSettings, RecoveryItem, MenuAction } from './desktop-api.js';
import { availableLocales, TARGET_LOCALES, REGIONAL_LOCALES, resolveLocale, resolveRegion, localeDirection, localeLabel, isMessageKey, message as translate, diagnosticKey, errorKey, formatNumber, formatDate, type MessageKey } from '@office-ex/i18n';
import {decorateOfficeButton,officeIcon,disposeOfficeRibbons} from './office-ribbon.js';
import {CompatibilitySession,compatibilityWorkspace} from './compatibility-workspace.js';
import {xlsxValueView,type XlsxPreviewState} from './xlsx-value-preview.js';
import {disposeWorkspaceResources,registerWorkspaceCleanup} from './workspace-lifecycle.js';

type WorkerType='inspect'|'serialize'|'recover'|'image'|'convert-doc'|'convert-docx'|'convert-xls'|'convert-xlsx'|'convert-ppt'|'convert-pptx';
interface Tab {rtd?:RtdAttachment;rtdConnecting?:boolean;id:string;name:string;token?:string;session?:DocumentSession;recoveryCopy?:true;sourceOverlay?:true;originalName?:string;compatibility?:CompatibilitySession;inspection?:Inspection;xlsxPreviewState?:XlsxPreviewState;textPreviewPage?:number;busy:boolean;error?:{code:string;message:string};lastCheckpoint?:string;slidesState?:SlidesViewState;pdfState?:PdfViewState;writerState?:WriterViewState;sheetsState?:SheetsViewState;format?:'docx'|'doc'|'xls'|'xlsx'|'pptx'|'ppt'|'oex'}
const $=<T extends HTMLElement>(selector:string):T=>document.querySelector<T>(selector)!;
const bridge:DesktopBridge=window.office;
const tabs=new Map<string,Tab>();
const closingTabs=new Set<string>();
const tasks=new Map<string,{worker:Worker;reject:(error:unknown)=>void;timer:ReturnType<typeof setTimeout>}>();
let windowRole:'home'|'document'='home';
let applicationKind:DocumentKind|undefined;
let active:string|null=null, taskCounter=0, recoveryItems:RecoveryItem[]=[], corruptRecovery=0, closing=false, composing=false;
let settings:PublicSettings={version:2,theme:'system',language:'system',region:'system',documentLanguage:'system',openInTabs:false,recent:[]};
let systemLocales:readonly string[]=['en-US'];
let appVersion='';
const uiLocale=()=>resolveLocale(settings.language,systemLocales);
const regionLocale=()=>resolveRegion(settings.region,systemLocales);
const t=(key:MessageKey,args?:Readonly<Record<string,string|number>>)=>translate(uiLocale(),key,args);
const number=(value:number,options?:Intl.NumberFormatOptions)=>formatNumber(regionLocale(),value,options);
function text<K extends keyof HTMLElementTagNameMap>(tag:K,value:string,className?:string):HTMLElementTagNameMap[K]{const el=document.createElement(tag);el.textContent=value;if(className)el.className=className;return el;}
function button(label:string,action:()=>void,className?:string):HTMLButtonElement{const el=text('button',label,className);el.type='button';el.onclick=action;return el;}
function unwrap<T>(result:Result<T>):T{if(!result.ok)throw new OfficeError(result.error.code,result.error.message);return result.value;}
function errorMessage(error:unknown):void{const failure=asFailure(error);const key:MessageKey=failure.message==='pdf.font-not-approved'||failure.message==='pdf.font-unavailable'?'pdfFontPolicy':failure.message==='pdf.encrypted'?'pdfEncrypted':failure.message==='pdf.sheets-print-rules-unavailable'?'pdfSheetsBlocked':errorKey(failure.code);notify(key,failure.code!=='cancelled',failure.code==='cancelled'?undefined:failure.message);}
let notification:{key:MessageKey;error:boolean;detail?:string}|undefined;
function message(value:string,error=false):void{notification=undefined;showMessage(value,error);}
function showMessage(value:string,error=false,detail?:string):void{const node=$('#message');node.hidden=!value;node.textContent=value;node.classList.toggle('error',error);node.title=detail??'';}
function notify(key:MessageKey,error=false,detail?:string):void{notification={key,error,detail};showMessage(t(key),error,detail);}
function run(work:()=>Promise<unknown>):void{void work().catch(errorMessage);}
function isSaving(session:DocumentSession|undefined):boolean{return session?.saveState==='saving';}
function current():Tab|undefined{return active?tabs.get(active):undefined;}
function editorKind(tab:Tab|undefined):DocumentKind|undefined{return tab?.session?.snapshot().document.kind??(tab?officeEditorKind(tab.name):undefined);}
function displayTitle(tab:Tab):string{return tab.format==='docx'||tab.format==='doc'||tab.format==='xls'||tab.format==='xlsx'||tab.format==='pptx'||tab.format==='ppt'?tab.name:tab.session?.snapshot().document.title??tab.name;}
function formatLabel(tab:Tab):string{return t(tab.format==='docx'?'docxDocument':tab.format==='doc'?'docDocument':tab.format==='xls'?'xlsDocument':tab.format==='xlsx'?'xlsxDocument':tab.format==='pptx'?'pptxDocument':tab.format==='ppt'?'pptDocument':'draftLabel');}
function cancelTask(id:string):void{const task=tasks.get(id);if(task){task.worker.terminate();clearTimeout(task.timer);tasks.delete(id);task.reject(new OfficeError('cancelled','Task cancelled'));}}
function task<T>(id:string,type:WorkerType,payload:{bytes?:Uint8Array;filename?:string;documentId?:string;document?:unknown}):Promise<T>{
  cancelTask(id);
  if(tasks.size>=4)return Promise.reject(new OfficeError('limit','Worker concurrency budget exceeded'));
  return new Promise((resolve,reject)=>{
    const worker=new Worker(new URL('./format-worker.js',import.meta.url),{type:'module'}),request=++taskCounter;
    const finish=():void=>{const current=tasks.get(id);if(current?.worker===worker){clearTimeout(current.timer);tasks.delete(id);}worker.terminate();};
    const timer=setTimeout(()=>{finish();reject(new OfficeError('limit','Worker exceeded the 15 second task budget'));},15_000);
    tasks.set(id,{worker,reject,timer});
    worker.onmessage=(event:MessageEvent<Result<T>&{id:number}>)=>{if(event.data.id!==request)return;finish();try{resolve(unwrap(event.data));}catch(e){reject(e);}};
    worker.onerror=()=>{finish();reject(new OfficeError('internal','Isolated task failed'));};
    worker.onmessageerror=()=>{finish();reject(new OfficeError('internal','Isolated task returned an unreadable message'));};
    try{worker.postMessage({id:request,type,...payload});}
    catch(error){finish();reject(error);}

  });
}
async function syncTabs():Promise<void>{unwrap(await bridge.updateTabs([...tabs.values()].map(tab=>({id:tab.id,title:displayTitle(tab),dirty:tab.session?.dirty??tab.compatibility?.dirty??false,revision:tab.session?.revision??tab.compatibility?.revision??0,...(editorKind(tab)?{editorKind:editorKind(tab)}:{})}))));}
function applyTheme():void{const dark=settings.theme==='dark'||settings.theme==='system'&&matchMedia('(prefers-color-scheme:dark)').matches;document.documentElement.dataset.theme=dark?'dark':'light';document.documentElement.lang=uiLocale();document.documentElement.dir=localeDirection(uiLocale());}
function applyLanguage():void{
  for(const node of document.querySelectorAll<HTMLElement>('[data-i18n]')){const key=node.dataset.i18n;if(isMessageKey(key))node.textContent=t(key);}
  for(const node of document.querySelectorAll<HTMLElement>('[data-i18n-aria]')){const key=node.dataset.i18nAria;if(isMessageKey(key))node.setAttribute('aria-label',t(key));}
  for(const id of ['language','region','document-language']){const select=$<HTMLSelectElement>('#'+id);for(const option of Array.from(select.options)){if(option.value!=='system'&&option.value!=='und')option.textContent=localeLabel(option.value,uiLocale())+' ('+option.value+')';}}
  applyTheme();
  if(notification)showMessage(t(notification.key),notification.error,notification.detail);
  $('#region-sample').textContent=number(12345.67,{minimumFractionDigits:2,maximumFractionDigits:2})+' · '+formatDate(regionLocale(),new Date(2026,10,24,12),{dateStyle:'medium'});
}
function fillLocaleSelects():void{
  for(const [id,values] of [['language',availableLocales()],['region',REGIONAL_LOCALES],['document-language',TARGET_LOCALES.map(x=>x[0])]] as const){
    const select=$<HTMLSelectElement>('#'+id);select.replaceChildren();
    const system=text('option',t('system'));system.value='system';system.dataset.i18n='system';select.append(system);
    for(const locale of values){const item=text('option',localeLabel(locale,uiLocale())+' ('+locale+')');item.value=locale;select.append(item);}
    if(id==='document-language'){const item=text('option','und');item.value='und';select.append(item);}
  }
}
function renderLocalized():void{
  const content=$('#content'),scroll=content.scrollTop,left=content.scrollLeft;
  render();content.scrollTop=scroll;content.scrollLeft=left;
}
type HomeSection='overview'|'new'|'recent'|'recovery';
let homeSection:HomeSection='overview';
const newButton=$<HTMLButtonElement>('#new-menu'),newOrigin=document.createComment('new menu origin'),fileActions=$('.titlebar-file-actions'),actions=$('.toolbar-actions');
newButton.before(newOrigin);
let editingShell=false;
function shellMode(editing:boolean):void{
 if(editing!==editingShell){editingShell=editing;if(editing)fileActions.prepend(newButton);else newOrigin.after(newButton);}
 $('#app').classList.toggle('office-editor-shell',editing);actions.hidden=!editing;
}
function stableIconButton(b:HTMLButtonElement,label:string,icon:string,compact=false):void{
 const identity=label+'|'+icon+'|'+compact;
 if(b.dataset.commandIdentity===identity&&b.querySelector('svg'))return;
 b.dataset.commandIdentity=identity;b.textContent=label;delete b.dataset.officeIcon;b.classList.remove('office-command','office-command-icon');decorateOfficeButton(b,icon,compact);
}
// Product identity is deliberately separate from the translated document kind.
function aboutLabel():string{return t('productAbout').replace(OFFICE_PRODUCT_NAME,officeEditorName(applicationKind));}
function syncAboutBrand():void{
 const name=officeEditorName(applicationKind),src='./'+(applicationKind?OFFICE_EDITOR_BRANDS[applicationKind]:'office-ex')+'.png';
 $('#about-title').textContent=aboutLabel();$('#about-product-name').textContent=name;
 const image=$<HTMLImageElement>('#about-product-icon');if(image.getAttribute('src')!==src)image.src=src;
}
function quickButtonLabels():void{
 for(const [id,key,icon]of [['undo','undo','undo'],['redo','redo','redo'],['save-as','saveAs','save'],['save','save','save'],['open','open','folder'],['new-menu','homeNew','add'],['settings','settings','settings'],['about','productAbout','info'],['workspace-nav','workspace','home'],['recent-nav','recent','clock'],['recovery-nav','recoveries','recovery']] as const){
   const b=$<HTMLButtonElement>('#'+id);
   const label=id==='about'?aboutLabel():id==='save'&&current()&&!current()?.session&&!current()?.compatibility?t('copy'):t(key);
   stableIconButton(b,label,icon,['undo','redo','settings','about'].includes(id)||editingShell&&['open','new-menu'].includes(id));
 }
 for(const [id,section]of [['workspace-nav','overview'],['new-menu','new'],['recent-nav','recent'],['recovery-nav','recovery']] as const){
  const b=$('#'+id);if(!editingShell&&section===homeSection)b.setAttribute('aria-current','page');else b.removeAttribute('aria-current');
 }
}
function recent():void{
 const list=document.querySelector<HTMLElement>('#recent-list');if(!list)return;
 list.replaceChildren();
 const items=settings.recent.slice(0,homeSection==='recent'?20:6);
 if(!items.length){
  const empty=text('div','','home-empty');empty.append(officeIcon('clock'),text('span',t('noRecent')));list.append(empty);return;
 }
 for(const item of items){
  const ext=/\.([A-Za-z0-9]{1,8})$/.exec(item.name)?.[1]?.toLowerCase()??'';
  const type=['doc','docx'].includes(ext)?'writer':['xls','xlsx'].includes(ext)?'sheets':['ppt','pptx'].includes(ext)?'slides':ext==='pdf'?'pdf':'file';
  const b=button('',()=>run(async()=>{const file=unwrap(await bridge.openRecent(item.id));if(file)await openFile(file);}),'recent-item home-recent-row');
  b.title=item.name;b.append(moduleMark(type,true),text('span',item.name,'home-recent-name'),text('span',ext.toUpperCase()||'—','home-recent-format'),text('time',item.lastUsedAt===undefined?'':formatDate(regionLocale(),item.lastUsedAt,{dateStyle:'medium',timeStyle:'short'}),'home-recent-date'));
  list.append(b);
 }
}
function moduleMark(kind:string,small=false):HTMLElement{
 const el=text('span','','home-module-mark');el.dataset.moduleKind=kind;el.classList.toggle('small',small);el.setAttribute('aria-hidden','true');
 if(kind==='writer'||kind==='sheets'||kind==='slides'){
  const image=document.createElement('img');image.src='./'+OFFICE_EDITOR_BRANDS[kind]+'.png';image.alt='';image.draggable=false;el.classList.add('approved-module-brand');el.append(image);
 }else el.append(officeIcon(kind==='pdf'?'page':'file'));
 return el;
}
function showHome(section:HomeSection):void{
 if(windowRole==='document'){run(async()=>{if(composing||!flushInputs())return;unwrap(await bridge.showHome());});return;}
 if(composing){notify('finishComposition');return;}if(!flushInputs())return;releaseSheetCalculation();active=null;homeSection=section;render();
}
type DocumentTabView={element:HTMLElement;title:HTMLElement;close:HTMLButtonElement;kind?:DocumentKind};
const tabViews=new Map<string,DocumentTabView>();
const switcher=$<HTMLButtonElement>('#document-switcher');
let lastChromeActive:string|null=null;
function activateTab(id:string,focus=false):boolean{
 if(!tabs.has(id)||closingTabs.has(id))return false;
 // Re-clicking the selected document must not destroy an editor or its
 // caret, live formula input, open panel, or pending calculation.
 if(active!==id){
  if(composing){notify('finishComposition');return false;}if(!flushInputs())return false;
  if(!tabs.has(id)||closingTabs.has(id))return false;
  releaseSheetCalculation();active=id;render();
 }
 if(focus)tabViews.get(id)?.element.focus({preventScroll:true});
 return true;
}
function ensureTabVisible(element:HTMLElement):void{
 const list=$('#tablist'),rect=element.getBoundingClientRect(),bounds=list.getBoundingClientRect();
 if(rect.left<bounds.left)list.scrollLeft+=rect.left-bounds.left-3;
 else if(rect.right>bounds.right)list.scrollLeft+=rect.right-bounds.right+3;
}
function updateDocumentTabs():void{
 const list=$('#tablist');
 for(const [id,view]of tabViews)if(!tabs.has(id)){view.element.remove();tabViews.delete(id);}
 for(const tab of tabs.values()){
  let view=tabViews.get(tab.id);
  const kind=editorKind(tab),title=displayTitle(tab),dirty=tab.session?.dirty??tab.compatibility?.dirty??false;
  if(!view){
   const element=document.createElement('div');element.className='tab';element.id='document-tab-'+tab.id;element.dataset.tabId=tab.id;element.setAttribute('role','tab');element.setAttribute('aria-controls','content');
   const label=text('span','','tab-title'),close=button('×',()=>{},'tab-close');close.tabIndex=-1;close.onclick=e=>{e.stopPropagation();run(async()=>{await closeTab(tab.id);});};
   element.append(label,close);element.onclick=()=>{activateTab(tab.id);};
   element.onkeydown=e=>{
    if(e.target!==element||e.isComposing)return;
    if(e.key==='Delete'){e.preventDefault();run(async()=>{if(await closeTab(tab.id)){const selected=active&&tabViews.get(active);if(selected)selected.element.focus({preventScroll:true});else $('#home').focus({preventScroll:true});}});return;}
    if(e.key==='Enter'||e.key===' '){e.preventDefault();activateTab(tab.id,true);return;}
    if(!['ArrowLeft','ArrowRight','Home','End'].includes(e.key))return;
    e.preventDefault();const ids=[...tabs.keys()],i=ids.indexOf(tab.id),forward=(e.key==='ArrowRight')===(localeDirection(uiLocale())==='ltr');
    const next=e.key==='Home'?ids[0]:e.key==='End'?ids.at(-1):ids[(i+(forward?1:ids.length-1))%ids.length];
    if(next)activateTab(next,true);
   };
   view={element,title:label,close};tabViews.set(tab.id,view);list.append(element);
  }
  if(view.kind!==kind){
   view.element.querySelector('.home-module-mark')?.remove();
   if(kind){view.element.dataset.editorKind=kind;view.element.prepend(moduleMark(kind,true));}else delete view.element.dataset.editorKind;
   view.kind=kind;
  }
  const selected=tab.id===active;
  view.element.setAttribute('aria-busy',String(tab.busy||isSaving(tab.session)||!!tab.compatibility?.saving));
  view.element.setAttribute('aria-selected',String(selected));view.element.tabIndex=selected||active===null&&tabs.keys().next().value===tab.id?0:-1;
  view.element.title=(kind?officeEditorName(kind)+' · ':'')+title;
  const label=(dirty?'• ':'')+title;
  if(view.title.textContent!==label)view.title.textContent=label;
  view.close.setAttribute('aria-label',t('close')+' '+title);view.close.title=t('close')+' '+title;
 }
 switcher.hidden=tabs.size<2;switcher.title=t('documentSwitcher');switcher.setAttribute('aria-label',t('documentSwitcher')+' ('+tabs.size+')');
 switcher.querySelector<HTMLElement>('.document-switcher-count')!.textContent=number(tabs.size);
 const content=$('#content');
 if(active&&tabs.has(active)){content.setAttribute('role','tabpanel');content.setAttribute('aria-labelledby','document-tab-'+active);}
 else{content.removeAttribute('role');content.removeAttribute('aria-labelledby');}
 if(lastChromeActive!==active){lastChromeActive=active;const selected=active&&tabViews.get(active);if(selected)requestAnimationFrame(()=>{if(selected.element.isConnected&&selected.element.getAttribute('aria-selected')==='true')ensureTabVisible(selected.element);});}
}
switcher.append(officeIcon('chevron'),text('span','','document-switcher-count'));
switcher.onclick=()=>{
 if(composing||document.querySelector('dialog[open]')||!flushInputs()||tabs.size<2)return;
 const dialog=document.createElement('dialog');dialog.id='document-switcher-dialog';dialog.className='office-command-dialog document-switcher-dialog';
 const heading=text('h2',t('documentSwitcher'));heading.id='document-switcher-heading';dialog.setAttribute('aria-labelledby',heading.id);
 const list=text('div','','document-switcher-list');list.setAttribute('role','list');
 let activated=false;
 const items:HTMLButtonElement[]=[];
 for(const tab of tabs.values()){
  const kind=editorKind(tab),title=displayTitle(tab),dirty=tab.session?.dirty??tab.compatibility?.dirty??false;
  const row=button('',()=>{if(!tabs.has(tab.id)||closingTabs.has(tab.id))return;activated=true;dialog.close();if(!activateTab(tab.id,true))activated=false;},'document-switcher-row');
  row.dataset.tabId=tab.id;row.setAttribute('aria-current',tab.id===active?'true':'false');row.title=title;row.disabled=closingTabs.has(tab.id);
  row.append(moduleMark(kind??'file',true),text('span',(dirty?'• ':'')+title,'document-switcher-name'),text('small',kind?officeEditorName(kind):'', 'document-switcher-kind'));
  const item=text('div','');item.setAttribute('role','listitem');item.append(row);list.append(item);items.push(row);
 }
 list.onkeydown=e=>{if(!['ArrowDown','ArrowUp','Home','End'].includes(e.key)||e.isComposing)return;e.preventDefault();const enabled=items.filter(item=>!item.disabled),i=enabled.indexOf(document.activeElement as HTMLButtonElement);const target=e.key==='Home'?enabled[0]:e.key==='End'?enabled.at(-1):enabled[(i+(e.key==='ArrowDown'?1:enabled.length-1))%enabled.length];target?.focus();};
 const close=button(t('close'),()=>dialog.close());dialog.append(heading,list,close);
 dialog.addEventListener('close',()=>{dialog.remove();if(!activated&&switcher.isConnected&&!switcher.hidden)switcher.focus({preventScroll:true});},{once:true});
 document.body.append(dialog);dialog.showModal();(items.find(item=>item.getAttribute('aria-current')==='true'&&!item.disabled)??items.find(item=>!item.disabled)??close).focus();
};
new ResizeObserver(()=>{const selected=active&&tabViews.get(active);if(selected)ensureTabVisible(selected.element);}).observe($('#tablist'));
function chrome():void{
  updateDocumentTabs();
  const tab=current(),session=tab?.session,kind=editorKind(tab)??applicationKind;
  shellMode(!!tab);document.title=tab?displayTitle(tab)+' — '+officeEditorName(kind):officeEditorName(applicationKind);
  const brand=$('#home'),suite=brand.querySelector<HTMLImageElement>('.brand-icon')!;
  const icon='./'+(kind?OFFICE_EDITOR_BRANDS[kind]:'office-ex')+'.png';
  if(suite.getAttribute('src')!==icon)suite.src=icon;
  suite.hidden=false;suite.draggable=false;
  const displayName=officeEditorName(kind);$('#brand-name').textContent=displayName;
  brand.title=t('homeLabel').replace(OFFICE_PRODUCT_NAME,displayName);brand.setAttribute('aria-label',brand.title);
  syncAboutBrand();
  if(kind)document.documentElement.dataset.editorIdentity=kind;else delete document.documentElement.dataset.editorIdentity;
  $('#breadcrumb').textContent=tab?(session?`${t(session.snapshot().document.kind)} / ${formatLabel(tab)}`:t('diagnostics')):t('workspace');
  const compatible=tab?.compatibility;
  $<HTMLButtonElement>('#undo').disabled=!(session?.canUndo??compatible?.canUndo)||Boolean(tab?.busy)||session?.saveState==='saving';$<HTMLButtonElement>('#redo').disabled=!(session?.canRedo??compatible?.canRedo)||Boolean(tab?.busy)||session?.saveState==='saving';
  $<HTMLButtonElement>('#save').disabled=!tab||tab.busy||session?.saveState==='saving'||!!compatible?.saving||(!session&&!tab.inspection);
  $<HTMLButtonElement>('#save-as').disabled=!tab||tab.busy||session?.saveState==='saving'||!!compatible?.saving||(!session&&!tab.inspection);
  const original=document.querySelector<HTMLButtonElement>('#editable-copy-original');if(original)original.disabled=!!session?.dirty||session?.saveState==='saving'||!!tab?.busy||!!(tab?.sourceOverlay&&tab.lastCheckpoint);
  const overlay=document.querySelector<HTMLButtonElement>('#source-overlay-copy');if(overlay)overlay.disabled=session?.saveState==='saving'||!!tab?.busy;
  quickButtonLabels();
  $('#status').textContent=tab?.busy?t('working'):t('ready');$('#document-status').textContent=tab?.sourceOverlay?t('sourceOverlayTitle')+' · '+t(session?.dirty?'unsaved':'saved'):tab?.recoveryCopy?t('editableCopyTitle')+' · '+t('unsaved'):session?`${t('revision')} ${session.revision} · ${session.dirty?t('unsaved'):t('saved')}`:compatible?t('compatibilityEditTitle')+' · '+t(compatible.dirty?'unsaved':'saved'):tab?.inspection?t('readOnly'):'';
}
function home():void{
 // The home page never carries a stale normal-save banner from a closed editor.
 if(notification?.key==='savedNote'&&!notification.error)message('');
 const content=$('#content');content.classList.add('home-content');content.replaceChildren();
 const workspace=text('div','','home-workspace');content.append(workspace);
 const hero=text('div','','home-hero');
 const title=homeSection==='overview'?t('welcome'):homeSection==='new'?t('homeNew'):homeSection==='recent'?t('recent'):t('recoveries');
 hero.append(text('h1',title));if(homeSection==='overview')hero.append(text('p',t('welcomeSub'),'intro'));workspace.append(hero);
 if(homeSection==='overview'||homeSection==='new'){
  const cards=text('div','','home-products');
  for(const [kind,desc,modern]of [['writer','writerSub','docx'],['sheets','sheetsSub','xlsx'],['slides','slidesSub','pptx']] as const){
   if(applicationKind&&kind!==applicationKind)continue;
   const card=button('',()=>run(()=>newDraft(kind,undefined,modern)),'product-card home-product');card.id='new-'+modern;card.dataset.product=kind;card.title=t(modern==='docx'?'docxNew':modern==='xlsx'?'xlsxNew':'pptxNew');
   const labels=text('span','','home-product-copy');labels.append(text('strong',officeEditorName(kind)),text('small',t(desc)));
   const arrow=officeIcon('arrowNext');arrow.classList.add('home-product-arrow');card.append(moduleMark(kind),labels,arrow);cards.append(card);
  }
  workspace.append(cards);
  // Legacy and internal draft actions remain one click away under New.
  const more=text('details','','home-other-formats');more.open=homeSection==='new';
  more.append(text('summary',t('homeOtherFormats')));
  const legacy=text('div','','home-legacy-actions');
  for(const [kind,format,key]of [['writer','doc','docNew'],['sheets','xls','xlsNew'],['slides','ppt','pptNew']] as const){if(applicationKind&&kind!==applicationKind)continue;const b=button(t(key),()=>run(()=>newDraft(kind,undefined,format)));b.id='new-'+format;legacy.append(b);}
  more.append(legacy);
  const drafts=text('details','','internal-drafts');drafts.append(text('summary',t('draftHint')));
  const links=text('div','','draft-links');
  for(const kind of ['writer','sheets','slides'] as const){if(applicationKind&&kind!==applicationKind)continue;const b=button(t(kind),()=>run(()=>newDraft(kind)),'draft-card internal-draft-card');b.dataset.kind=kind;links.append(b);}
  drafts.append(links);more.append(drafts);workspace.append(more);
 }
 if(homeSection==='overview'||homeSection==='recent'){
  const recentSection=text('section','','home-recent-section');
  const heading=text('div','','home-section-heading');if(homeSection==='overview'){heading.append(text('h2',t('recent')));if(settings.recent.length>6)heading.append(button(t('homeMore'),()=>showHome('recent'),'home-text-button'));}
  else if(settings.recent.length)heading.append(button(t('clearRecent'),()=>run(async()=>{settings=unwrap(await bridge.updateSettings({clearRecent:true}));render();notify('clearDone');}),'home-text-button'));
  recentSection.append(heading,text('div','','home-recent-list'));recentSection.lastElementChild!.id='recent-list';workspace.append(recentSection);recent();
 }
 if(homeSection==='overview'&&(recoveryItems.length||corruptRecovery)||homeSection==='recovery'){
  const recovery=text('section','','home-recovery-section'),heading=text('div','','home-section-heading');
  if(homeSection==='overview')heading.append(text('h2',t('recoveries')));recovery.append(heading);
  if(!recoveryItems.length)recovery.append(text('div',t('homeNoRecovery'),'home-empty'));
  for(const entry of recoveryItems.slice(0,homeSection==='recovery'?20:4)){
   const row=text('div','','recovery-item');row.append(text('span',t('snapshot')+' · '+formatDate(regionLocale(),entry.createdAt)+' · '+number(Math.ceil(entry.byteLength/1024))+' KB'),button(t('restore'),()=>run(()=>restore(entry))),button(t('discard'),()=>run(async()=>{unwrap(await bridge.discardRecovery(entry.id));recoveryItems=recoveryItems.filter(e=>e.id!==entry.id);render();})));recovery.append(row);
  }
  if(corruptRecovery)recovery.append(text('p',t('recoveryCorrupt'),'diagnostic error'));workspace.append(recovery);
 }
 // File drop remains available across the entire app, without a giant drop card.
}
function execute(tab:Tab,command:DocumentCommand,rerender=true,validationApproved=false):boolean{
 try{
  const snapshot=tab.session!.snapshot();command=preparePivotEdit(snapshot,command);
  const issues=validateCellEditCommand(snapshot,command,()=>performance.now());
  if(issues.length){
   const blocked=issues.find(i=>i.reason==='uncomputed'||i.rule.errorStyle==='stop'),issue=blocked??issues[0]!;
   const detail=(issue.rule.errorTitle?issue.rule.errorTitle+' — ':'')+(issue.reason==='uncomputed'?t('sheetValidationUnavailable'):issue.rule.error||t('sheetValidationInvalid'));
   if(blocked){message(detail,true);return false;}
   const alert=t(issue.rule.errorStyle==='warning'?'sheetValidationWarning':'sheetValidationInformation')+' — '+detail+(issues.length>1?' ('+issues.length+')':'');
   if(!validationApproved){
    // The original edit is not applied until the user explicitly accepts the
    // exact revision-bound command. The modal uses the app's own UI, including
    // on sandboxed/headless Electron; no native JS dialog or bridge is needed.
    if(document.getElementById('sheet-validation-alert-dialog'))return false;
    const dialog=document.createElement('dialog');dialog.id='sheet-validation-alert-dialog';dialog.className='sheet-validation-alert';
    const heading=text('h2',t(issue.rule.errorStyle==='warning'?'sheetValidationWarning':'sheetValidationInformation'));heading.id='sheet-validation-alert-title';dialog.setAttribute('aria-labelledby',heading.id);
    const previous=document.activeElement as HTMLElement|null;
    let closed=false;
    const close=()=>{if(closed)return false;closed=true;if(dialog.open)dialog.close();dialog.remove();return true;};
    const cancel=()=>{if(!close())return;message(detail,true);if(previous?.isConnected)previous.focus();};
    const reject=button(t('cancel'),cancel);reject.id='sheet-validation-alert-cancel';
    const accept=button(t('dataApply'),()=>{
      if(!close())return;
      if(current()!==tab||!tab.session||tab.session.revision!==snapshot.revision){errorMessage(new OfficeError('conflict','Validation confirmation is stale'));return;}
      if(tab.sheetsState)tab.sheetsState.calculatedRevision=undefined;
      if(execute(tab,command,true,true))queueMicrotask(()=>{if(current()===tab)document.querySelector<HTMLElement>('#sheets-scroll')?.focus();});
    });accept.id='sheet-validation-alert-accept';
    const actions=text('div','','sheet-audit-actions');actions.append(reject,accept);
    dialog.append(heading,text('p',alert),text('p',t('sheetValidationProceed')),actions);
    dialog.addEventListener('cancel',event=>{event.preventDefault();cancel();});
    document.body.append(dialog);dialog.showModal();reject.focus();
    return false;
   }
  }
  tab.session!.execute(command);message('');if(rerender)render();else chrome();run(syncTabs);return true;
 }catch(error){errorMessage(error);return false;}
}
interface RtdAttachment {readonly binding:string;readonly name:string;lastPayload:string;timer?:ReturnType<typeof setTimeout>}
function rtdReady(tab:Tab):boolean{
 const focus=document.activeElement;
 return current()===tab&&!!tab.session&&!tab.busy&&!isSaving(tab.session)&&!composing&&!closing&&!closingTabs.has(tab.id)&&!document.querySelector('dialog[open]')&&!(focus instanceof HTMLInputElement||focus instanceof HTMLTextAreaElement||focus instanceof HTMLSelectElement||focus instanceof HTMLElement&&focus.isContentEditable);
}
async function stopLocalRtd(tab:Tab,refresh=true):Promise<void>{
 const state=tab.rtd;tab.rtd=undefined;if(state?.timer!==undefined)clearTimeout(state.timer);
 if(state)unwrap(await bridge.disconnectRtd(tab.id));
 if(refresh&&current()===tab)render();
}
function confirmLocalRtd(fileName:string,rangeName:string):Promise<boolean>{
 return new Promise(resolve=>{
  const dialog=document.createElement('dialog');dialog.id='sheet-rtd-confirm';dialog.className='sheet-validation-alert';
  let done=false;const finish=(value:boolean)=>{if(done)return;done=true;if(dialog.open)dialog.close();dialog.remove();resolve(value);};
  const heading=text('h2',t('sheetRtdConnect'));heading.id='sheet-rtd-confirm-title';dialog.setAttribute('aria-labelledby',heading.id);
  const cancel=button(t('cancel'),()=>finish(false));cancel.id='sheet-rtd-cancel';
  const approve=button(t('dataApply'),()=>finish(true));approve.id='sheet-rtd-approve';
  const actions=text('div','','sheet-audit-actions');actions.append(cancel,approve);
  dialog.append(heading,text('p',t('sheetRtdConfirm')),text('p',fileName+' → '+rangeName),actions);
  dialog.addEventListener('cancel',e=>{e.preventDefault();finish(false);});
  dialog.addEventListener('close',()=>finish(false));document.body.append(dialog);dialog.showModal();cancel.focus();
 });
}
function scheduleLocalRtd(tab:Tab,state:RtdAttachment):void{
 if(tab.rtd!==state)return;
 state.timer=setTimeout(async()=>{
  state.timer=undefined;
  try{
   if(!rtdReady(tab)||tab.rtd!==state)return;
   const session=tab.session!,revision=session.revision;
   const snapshot=unwrap(await bridge.readRtd(tab.id));
   if(!snapshot||!rtdReady(tab)||tab.rtd!==state||tab.session!==session||session.revision!==revision)return;
   const plan=planLocalRtdFeed(session.snapshot(),snapshot.feed);
   if(plan.binding!==state.binding)throw new OfficeError('conflict','The authorized RTD cache range moved');
   const payload=JSON.stringify(snapshot.feed);
   if(payload===state.lastPayload)return;
   const focusGrid=document.activeElement?.id==='sheets-scroll';
   if(plan.command&&!execute(tab,plan.command,true))throw new OfficeError('conflict','RTD cache update was rejected');
   state.lastPayload=payload;
   if(focusGrid&&current()===tab)document.querySelector<HTMLElement>('#sheets-scroll')?.focus();
  }catch(e){
   if(tab.rtd===state){
    await stopLocalRtd(tab).catch(()=>{});
    errorMessage(e);
   }
  }finally{if(tab.rtd===state)scheduleLocalRtd(tab,state);}
 },2000);
}
async function toggleLocalRtd(tab:Tab):Promise<void>{
 if(tab.rtd){await stopLocalRtd(tab);return;}
 if(tab.rtdConnecting||current()!==tab||!tab.session||tab.sourceOverlay||tab.recoveryCopy||tab.format==='xls'||isSaving(tab.session)||composing)return;
 if(!flushInputs())return;
 tab.rtdConnecting=true;let picked=false;
 try{
  const session=tab.session,revision=session.revision;
  await syncTabs();
  const selected=unwrap(await bridge.connectRtd(tab.id));
  if(!selected)return;picked=true;
  if(current()!==tab||tab.session!==session||session.revision!==revision)throw new OfficeError('conflict','Workbook changed during RTD attachment');
  const plan=planLocalRtdFeed(session.snapshot(),selected.feed);
  if(!await confirmLocalRtd(selected.fileName,plan.name))return;
  if(current()!==tab||tab.session!==session||session.revision!==revision||isSaving(session))throw new OfficeError('conflict','Workbook changed during RTD authorization');
  if(plan.command&&!execute(tab,plan.command,false))throw new OfficeError('conflict','RTD cache update was rejected');
  const state:RtdAttachment={binding:plan.binding,name:plan.name,lastPayload:JSON.stringify(selected.feed)};
  tab.rtd=state;picked=false;render();scheduleLocalRtd(tab,state);
 }finally{
  tab.rtdConnecting=false;
  if(picked)await bridge.disconnectRtd(tab.id).catch(()=>{});
 }
}


function activateEditableCopy(tab:Tab):void{
 const copy=tab.inspection?.editableCopy;if(!copy||tab.session?.dirty)return;
 if(copy.document.documentId!==tab.id)throw new OfficeError('invalid','Invalid editable-copy identity');
 tab.originalName??=tab.name;tab.sourceOverlay=tab.inspection?.sourceOverlay;
 tab.name=tab.sourceOverlay?tab.originalName:tab.originalName.replace(/\.(docx|xlsx|pptx)$/i,'')+' - '+t('editableCopyTitle')+'.'+copy.format;
 tab.session=new DocumentSession(copy.document,{saved:true});tab.format=copy.format;tab.recoveryCopy=tab.sourceOverlay?undefined:true;
 tab.compatibility=undefined;tab.writerState=undefined;tab.sheetsState=undefined;tab.slidesState=undefined;
}
function viewOriginal(tab:Tab):void{
 if((!tab.recoveryCopy&&!tab.sourceOverlay)||tab.session?.dirty||tab.session?.saveState==='saving'||tab.busy||tab.sourceOverlay&&tab.lastCheckpoint)return;
 tab.session=undefined;tab.format=undefined;tab.recoveryCopy=undefined;tab.sourceOverlay=undefined;tab.name=tab.originalName??tab.name;
 tab.writerState=undefined;tab.sheetsState=undefined;tab.slidesState=undefined;
 render();
}
function documentView(tab:Tab):void{
  const session=tab.session!,snapshot=session.snapshot(),model=snapshot.document,content=$('#content');content.replaceChildren();
  const header=document.createElement('div');header.className='document-header';const title=document.createElement('input');title.id='draft-title';title.dir='auto';title.value=displayTitle(tab);title.maxLength=1024;title.readOnly=tab.format==='docx'||tab.format==='doc'||tab.format==='xls'||tab.format==='xlsx'||tab.format==='pptx'||tab.format==='ppt';title.setAttribute('aria-label',t('draftTitle'));
  title.onchange=()=>{if(tab.format==='docx'||tab.format==='doc'||tab.format==='xls'||tab.format==='xlsx'||tab.format==='pptx'||tab.format==='ppt')return;execute(tab,{documentId:session.documentId,expectedRevision:session.revision,type:'document.rename',payload:{title:title.value}},false);};
  header.append(title,text('span',formatLabel(tab),'status-chip'));
  if(!tab.recoveryCopy&&!tab.sourceOverlay&&model.kind==='writer'&&(tab.format==='doc'||tab.format==='docx')){const convert=button(t(tab.format==='doc'?'convertDocx':'convertDoc'),()=>run(()=>convertWriter(tab)));convert.id='convert-writer';header.append(convert);}
  if(!tab.recoveryCopy&&!tab.sourceOverlay&&model.kind==='sheets'&&(tab.format==='xls'||tab.format==='xlsx')){const convert=button(t(tab.format==='xls'?'convertXlsx':'convertXls'),()=>run(()=>convertSheets(tab)));convert.id='convert-sheets';if(tab.inspection?.sheetsTemplateConversionBlocked){convert.disabled=true;convert.title=t('conversionBoundary');}header.append(convert);}
  if(!tab.recoveryCopy&&!tab.sourceOverlay&&model.kind==='slides'&&(tab.format==='ppt'||tab.format==='pptx')){const convert=button(t(tab.format==='ppt'?'convertPptx':'convertPpt'),()=>run(()=>convertSlides(tab)));convert.id='convert-slides';if(tab.inspection?.slidesTemplateConversionBlocked){convert.disabled=true;convert.title=t('errorUnsupported');}header.append(convert);}
  if(model.kind==='writer'||model.kind==='slides'||model.kind==='sheets'){const output=button(t('pdfExport'),()=>run(()=>exportCurrentPdf(tab)));output.id='export-pdf';const print=button(t('pdfPrint'),()=>run(()=>printCurrent(tab)));print.id='print-document';header.append(output,print);}for(const b of header.querySelectorAll<HTMLButtonElement>('button'))decorateOfficeButton(b,b.id==='print-document'?'print':b.id==='export-pdf'?'page':'copy');content.append(header);
  if(tab.sourceOverlay){
    const warning=text('section','','editable-copy-banner');warning.id='source-overlay-banner';warning.setAttribute('role','status');
    const info=text('div','');info.append(text('strong',t('sourceOverlayTitle')),text('p',t('sourceOverlayNotice')));
    const copy=button(t('sourceOverlayCopy'),()=>run(()=>save(tab,true,true)));copy.id='source-overlay-copy';copy.disabled=session.saveState==='saving';
    const original=button(t('editableCopyOriginal'),()=>viewOriginal(tab));original.id='editable-copy-original';original.disabled=session.dirty||!!tab.lastCheckpoint;warning.append(info,original,copy);content.append(warning);
  }else if(tab.recoveryCopy&&tab.inspection?.editableCopy){
    const warning=text('section','','editable-copy-banner');warning.id='editable-copy-banner';warning.setAttribute('role','status');
    const info=text('div','');info.append(text('strong',t('editableCopyTitle')),text('p',t('editableCopyNotice')));
    const loss=tab.inspection.editableCopy.losses;
    info.append(text('small',t('editableCopyLosses',{formatting:number(loss.formatting),objects:number(loss.objects),formulas:number(loss.formulas),visibility:number(loss.visibility),structure:number(loss.structure)})));
    warning.append(info);const original=button(t('editableCopyOriginal'),()=>viewOriginal(tab));original.id='editable-copy-original';original.disabled=session.dirty;warning.append(original);content.append(warning);
  }
  content.classList.add('office-document-content');content.dataset.editor=model.kind;
  const card=document.createElement('div');card.className='workspace-card';
  if(model.kind==='writer'){
    tab.writerState??={start:0,end:0,pageIndex:0};
    card.classList.add('writer-workspace-card');
    card.append(writerWorkspace({snapshot:()=>session.snapshot(),execute:command=>execute(tab,command,false),render,error:errorMessage,composing:()=>composing,setComposing:value=>{composing=value;},t,number,prepareImage:bytes=>task<ImageResource>(tab.id+'-image','image',{bytes}),isCurrent:()=>current()===tab,legacyWriter:tab.format==='doc'},tab.writerState));
  }else if(model.kind==='sheets'){
    tab.sheetsState??={row:1,column:1,anchorRow:1,anchorColumn:1,scrollTop:0,scrollLeft:0,inputMode:'canonical',cachedValues:tab.inspection?.sheetsCachedValues};
    card.classList.add('sheets-workspace-card');
    card.append(sheetsWorkspace({openWebLink:url=>run(async()=>{unwrap(await bridge.openWebLink(url));}),rtdToggle:tab.format==='xls'||tab.sourceOverlay||tab.recoveryCopy?undefined:()=>run(()=>toggleLocalRtd(tab)),rtdConnected:tab.rtd?.name,snapshot:()=>session.snapshot(),execute:command=>execute(tab,command,false),render,error:errorMessage,composing:()=>composing,setComposing:value=>{composing=value;},t,locale:regionLocale,isCurrent:()=>current()===tab,format:tab.format==='xls'||tab.format==='xlsx'?tab.format:'oex'},tab.sheetsState));
  }else{
    tab.slidesState??={selectedIds:[],zoom:0};card.classList.add('slides-workspace-card');
    card.append(slidesWorkspace({snapshot:()=>session.snapshot(),execute:command=>execute(tab,command,false),render,error:errorMessage,composing:()=>composing,setComposing:value=>{composing=value;},t,number,prepareImage:bytes=>task<ImageResource>(tab.id+'-image','image',{bytes}),isCurrent:()=>current()===tab,legacyPresentation:tab.format==='ppt'},tab.slidesState));
  }
  content.append(card);
  const note=text('p',t(tab.format==='docx'?'docxNote':tab.format==='doc'?'docNote':tab.format==='xls'?'xlsNote':tab.format==='xlsx'?'xlsxNote':tab.format==='pptx'||tab.format==='ppt'?'slidesFormatNote':'draftNote'),'boundary-note');
  const technical=document.createElement('details');technical.className='office-technical';technical.append(text('summary',t('diagnostics')),note);content.append(technical);
  const details=document.createElement('div');details.className='info-row';details.append(text('span',`${t('revision')}: ${session.revision}`),text('span',`${t('history')}: ${number(session.historyUsage.items)} · ${number(Math.ceil(session.historyUsage.bytes/1024))} KB`));
  // A real browser font measurement verifies the native provider without claiming pagination fidelity.
  technical.append(details);
}
function inspectionView(tab:Tab):void{
  const content=$('#content'),view=tab.inspection!;content.replaceChildren(text('div',t(view.xlsxValuePreview?'xlsxPreviewTitle':view.officeTextPreview?'officeTextPreviewTitle':'readOnly'),'eyebrow'),text('h1',tab.name));
  const row=document.createElement('div');row.className='info-row';row.append(text('span',`${t('format')}: ${view.detection.format.toUpperCase()}`),text('span',`${t('version')}: ${view.detection.version}`));content.append(row);
  if(view.editableCopy){const card=text('section','','workspace-card');card.append(text('h2',t('editableCopyTitle')),text('p',t('editableCopyNotice'),'boundary-note'),button(t('editableCopyOpen'),()=>{activateEditableCopy(tab);render();},'primary'));card.lastElementChild!.id='editable-copy-open';content.append(card);}
  const fallback=view.compatibilityWriter??view.compatibilityOffice;
  if(fallback){const card=text('section','','workspace-card');card.append(text('h2',t('compatibilityEditTitle')),text('p',t('compatibilityEditNotice'),'boundary-note'),button(t('compatibilityEditStart'),()=>{tab.compatibility=new CompatibilitySession(fallback);render();},'primary'));card.lastElementChild!.id='compatibility-edit-start';content.append(card);}
  const diags=document.createElement('div');diags.className='diagnostics';for(const diagnostic of view.report.diagnostics){const label=t(diagnosticKey(diagnostic.messageKey));diags.append(text('div',`${label}  [${diagnostic.featureId}]`,`diagnostic ${diagnostic.severity==='error'?'error':''}`));}content.append(diags);
  if(view.semanticFailure){const detail=document.createElement('details');detail.className='compatibility-detail';detail.open=true;detail.append(text('summary',t('semanticFailureDetail')),text('p',view.semanticFailure.detail,'muted'));content.append(detail);}
  if(view.xlsxValuePreview){const first=view.xlsxValuePreview.sheets[0]!;tab.xlsxPreviewState??={sheet:0,row:first.firstRow,column:first.firstColumn};content.append(xlsxValueView(view.xlsxValuePreview,tab.xlsxPreviewState,t));}
  if(view.officeTextPreview){const preview=document.createElement('section');preview.className='office-text-preview workspace-card';preview.id='office-text-preview';
    preview.append(text('p',t('officeTextPreviewNotice'),'boundary-note'));if(view.officeTextPreview.truncated)preview.append(text('p',t('xlsxPreviewLimited'),'diagnostic'));
    const pages=view.officeTextPreview.pages;let activePage=Math.min(pages.length-1,tab.textPreviewPage??0);const body=document.createElement('div');body.className='office-text-body';
    const select=document.createElement('select');select.id='office-text-preview-page';select.setAttribute('aria-label',t('officeTextPreviewTitle'));
    pages.forEach((p,i)=>{const o=text('option',number(i+1)+(p.title?' · '+p.title:''));o.value=String(i);select.append(o);});
    const paint=()=>{const p=pages[activePage]!;body.replaceChildren();if(!p.blocks.length)body.append(text('p','—','muted'));
      for(const block of p.blocks){if(block.kind==='paragraph'){const e=text('p',block.text||' ');e.dir='auto';body.append(e);}
        else{const viewport=document.createElement('div');viewport.className='office-text-table-wrap';const table=document.createElement('table');const tb=document.createElement('tbody');for(const row of block.rows){const tr=document.createElement('tr');for(const value of row){const cell=text('td',value);cell.dir='auto';tr.append(cell);}tb.append(tr);}table.append(tb);viewport.append(table);body.append(viewport);}}
    };
    if(view.officeTextPreview.kind==='slides'){select.value=String(activePage);select.onchange=()=>{activePage=Number(select.value);tab.textPreviewPage=activePage;paint();};preview.append(select);}preview.append(body);paint();content.append(preview);
  }
  if(view.legacyDocText){content.append(text('p',t('docTextPreview'),'boundary-note'));const preview=text('pre',view.legacyDocText.text.replace(/\r/g,'\n').replace(/[\x00-\x08\x0b-\x1f]/g,'�').slice(0,200000));preview.style.whiteSpace='pre-wrap';preview.dir='auto';preview.className='workspace-card copyable-text';content.append(preview);}
  const parts=document.createElement('details');parts.className='compatibility-detail';parts.open=!view.xlsxValuePreview&&!view.officeTextPreview;
  parts.append(text('summary',`${t('parts')} (${view.entries.length}) · ${view.sha256.slice(0,16)}…`));content.append(parts);
  if(!view.entries.length){parts.append(text('p',t('noEntries'),'muted'));return;}
  const table=document.createElement('table');table.className='parts-table';const thead=document.createElement('thead'),tr=document.createElement('tr');for(const value of [t('part'),t('size'),t('digest')])tr.append(text('th',value));thead.append(tr);table.append(thead);const body=document.createElement('tbody');
  for(const entry of view.entries.slice(0,500)){const tr=document.createElement('tr');tr.append(text('td',entry.name),text('td',`${number(entry.size)} B`),text('td',entry.sha256));body.append(tr);}table.append(body);parts.append(table);if(view.entries.length>500)parts.append(text('p',t('entriesLimited',{count:number(view.entries.length)}),'muted'));
}
function render():void{if(composing)return;disposeOfficeRibbons($('#content'));disposeWorkspaceResources($('#content'));$('#content').classList.remove('office-document-content','home-content');delete $('#content').dataset.editor;applyLanguage();chrome();const tab=current();if(!tab){home();return;}if(tab.busy){const content=$('#content');const loading=document.createElement('div');loading.className='loading';loading.append(text('span','','spinner'),text('span',t('reading')),button(t('cancel'),()=>{cancelTask(tab.id);tab.busy=false;render();}));content.replaceChildren(loading);return;}if(tab.error){$('#content').replaceChildren(text('h1',tab.name),text('p',t(errorKey(tab.error.code)),'diagnostic error'));return;}if(tab.session)documentView(tab);else if(tab.compatibility){const content=$('#content');content.replaceChildren(text('h1',tab.name),compatibilityWorkspace(tab.compatibility,{t,change:chrome,render,error:errorMessage,setComposing:value=>{composing=value;}}));}else if(tab.pdfState){const content=$('#content'),workspace=pdfWorkspace({t,error:errorMessage,isCurrent:()=>current()===tab,print:()=>printCurrent(tab)},tab.pdfState);registerWorkspaceCleanup(workspace,()=>tab.pdfState?.detach?.());content.replaceChildren(workspace);}else if(tab.inspection)inspectionView(tab);}
async function refreshSettings():Promise<void>{const init=unwrap(await bridge.initialize());settings=init.settings;systemLocales=init.systemLocales;applyLanguage();recent();}
async function newDraft(kind:DocumentKind,model?:OfficeDocument,format:'oex'|'docx'|'doc'|'xls'|'xlsx'|'pptx'|'ppt'='oex',local=false):Promise<void>{if(applicationKind&&kind!==applicationKind)throw new OfficeError('unsupported','Document kind does not belong to this editor');if(composing){notify('finishComposition');return;}if(!flushInputs())return;if(!local&&!model&&(!settings.openInTabs||windowRole==='document')){unwrap(await bridge.newWindow({kind,format}));return;}releaseSheetCalculation();if(tabs.size>=32)throw new OfficeError('limit',t('limitTabs'));const id=crypto.randomUUID();const document=model?validateDocument({...model,documentId:id,title:`${model.title} (${t('restore')})`}):createDocument(kind,id,`${t('untitled')} ${t(kind)}`);if((format==='doc'||format==='docx')&&document.kind!=='writer'||(format==='xls'||format==='xlsx')&&document.kind!=='sheets'||(format==='ppt'||format==='pptx')&&document.kind!=='slides')throw new OfficeError('invalid','Document kind does not match format');if(!model&&(document.kind==='writer'||document.kind==='slides')){const preference=settings.documentLanguage;const lang=preference==='system'?systemLocales.find(isDocumentLanguageTag)??'und':preference;document.defaultTextStyle.language=lang;if(format==='doc')document.defaultTextStyle.fontFamily='Arial';}
  const tab:Tab={id,name:document.title,session:new DocumentSession(document),busy:false,format};tabs.set(id,tab);active=id;await syncTabs();message('');render();}
async function convertWriter(tab:Tab):Promise<void>{
  if(composing||!tab.session||tab.busy||tab.session.saveState==='saving')return;
  if(tabs.size>=32)throw new OfficeError('limit',t('limitTabs'));
  // Do not discard opaque auxiliary parts on cross-format conversion.
  if(tab.format==='docx'&&tab.inspection&&(tab.inspection.entries.length!==3||tab.inspection.entries.some(e=>!['[Content_Types].xml','_rels/.rels','word/document.xml'].includes(e.name))))throw new OfficeError('unsupported',t('conversionBoundary'));
  const target=tab.format==='doc'?'docx':'doc',source=tab.session.snapshot();
  const id=crypto.randomUUID();
  const model=validateDocument({...source.document,documentId:id,title:displayTitle(tab).replace(/\.docx?$/i,'')});
  await task<boolean>(tab.id+'-convert',target==='doc'?'convert-doc':'convert-docx',{document:model,documentId:id});
  if(tab.session.revision!==source.revision||!tabs.has(tab.id))throw new OfficeError('conflict','Source changed during conversion');
  const next:Tab={id,name:model.title,session:new DocumentSession(model),busy:false,format:target};tabs.set(id,next);active=id;await syncTabs();render();
}
async function convertSheets(tab:Tab):Promise<void>{
  if(tab.inspection?.sheetsTemplateConversionBlocked)throw new OfficeError('unsupported',t('conversionBoundary'));
  if(composing||!tab.session||tab.busy||tab.session.saveState==='saving'||!flushInputs())return;
  if(tabs.size>=32)throw new OfficeError('limit',t('limitTabs'));
  const source=tab.session.snapshot(),target=tab.format==='xls'?'xlsx':'xls',id=crypto.randomUUID();
  const model=validateDocument({...source.document,documentId:id,title:displayTitle(tab).replace(/\.xlsx?$/i,'')});
  await task<boolean>(tab.id+'-convert',target==='xls'?'convert-xls':'convert-xlsx',{document:model,documentId:id});
  if(tab.session.revision!==source.revision||!tabs.has(tab.id))throw new OfficeError('conflict','Source changed during conversion');
  releaseSheetCalculation();tabs.set(id,{id,name:model.title,session:new DocumentSession(model),busy:false,format:target});active=id;await syncTabs();render();
}
async function convertSlides(tab:Tab):Promise<void>{
  if(tab.inspection?.slidesTemplateConversionBlocked)throw new OfficeError('unsupported','Conversion would discard source presentation layouts; save the original PPTX instead');
  if(composing||!tab.session||tab.busy||tab.session.saveState==='saving'||!flushInputs())return;
  if(tabs.size>=32)throw new OfficeError('limit',t('limitTabs'));
  const source=tab.session.snapshot(),target=tab.format==='ppt'?'pptx':'ppt',id=crypto.randomUUID();
  const model=validateDocument({...source.document,documentId:id,title:displayTitle(tab).replace(/\.pptx?$/i,'')});
  await task<boolean>(tab.id+'-convert',target==='ppt'?'convert-ppt':'convert-pptx',{document:model,documentId:id});
  if(tab.session.revision!==source.revision||!tabs.has(tab.id))throw new OfficeError('conflict','Source changed during conversion');
  tabs.set(id,{id,name:model.title,session:new DocumentSession(model),busy:false,format:target});active=id;await syncTabs();render();
}
async function exportCurrentPdf(tab:Tab|undefined):Promise<void>{
  if(!tab?.session||tab.busy||composing||tab.session.saveState==='saving'||!flushInputs())return;
  const snapshot=tab.session.snapshot();
  await syncTabs();tab.busy=true;chrome();
  try{
    const bytes=await task<Uint8Array>(tab.id+'-export','serialize',{document:snapshot.document});
    const result=unwrap(await bridge.exportPdf({documentId:tab.id,sourceToken:tab.token,bytes,revision:snapshot.revision,contentId:snapshot.contentId,saveAs:true,title:displayTitle(tab)}));
    if(result)notify(result.warnings.length?'pdfOutputWarning':'pdfExported');
  }finally{tab.busy=false;chrome();}
}
async function printCurrent(tab:Tab|undefined):Promise<void>{
  if(!tab||tab.busy||composing||tab.session?.saveState==='saving'||!flushInputs())return;
  const snapshot=tab.session?.snapshot();
  if(!snapshot&&!tab.pdfState)return;
  await syncTabs();tab.busy=true;chrome();
  try{
    const result=snapshot?unwrap(await bridge.print({kind:'document',documentId:tab.id,sourceToken:tab.token,revision:snapshot.revision,contentId:snapshot.contentId,bytes:await task<Uint8Array>(tab.id+'-print','serialize',{document:snapshot.document})})):unwrap(await bridge.print({kind:'pdf',documentId:tab.id,sourceToken:tab.token!,revision:0}));
    notify(result.warnings.length?'pdfOutputWarning':'pdfPrinted');
  }finally{tab.busy=false;chrome();}
}
async function openDialog():Promise<void>{if(composing){notify('finishComposition');return;}const file=unwrap(await bridge.openFile());if(file)await openFile(file);}
async function openFile(file:OpenFileResult):Promise<void>{
  if(composing||!flushInputs()){if(!file.duplicate&&!tabs.has(file.documentId))unwrap(await bridge.releaseDocument(file.documentId,false));notify('finishComposition');return;}
  if(file.duplicate&&tabs.has(file.documentId)){activateTab(file.documentId);return;}
  if(tabs.size>=32){unwrap(await bridge.releaseDocument(file.documentId,false));throw new OfficeError('limit',t('limitTabs'));}
  releaseSheetCalculation();
  const tab:Tab={id:file.documentId,name:file.name,token:file.token,busy:true};tabs.set(tab.id,tab);active=tab.id;await syncTabs();message('');render();
  try{const inspection=await task<Inspection>(tab.id,'inspect',{bytes:file.bytes,filename:file.name,documentId:file.documentId});if(!tabs.has(tab.id))return;tab.inspection=inspection;
    if(inspection.editableWriter){const model=inspection.editableWriter;if(model.kind!=='writer'||model.documentId!==tab.id)throw new OfficeError('invalid','Invalid DOCX model identity');tab.session=new DocumentSession(model,{saved:true});tab.format=inspection.editableWriterFormat??'docx';}
    else if(inspection.editableSheets){const model=inspection.editableSheets;if(model.kind!=='sheets'||model.documentId!==tab.id)throw new OfficeError('invalid','Invalid spreadsheet model identity');tab.session=new DocumentSession(model,{saved:true});tab.format=inspection.editableSheetsFormat??'xlsx';}
    else if(inspection.editableSlides){const model=inspection.editableSlides;if(model.kind!=='slides'||model.documentId!==tab.id)throw new OfficeError('invalid','Invalid presentation model identity');tab.session=new DocumentSession(model,{saved:true});tab.format=inspection.editableSlidesFormat??'pptx';}
    else if(inspection.editableCopy){activateEditableCopy(tab);}
    else if(inspection.detection.format==='pdf'){tab.pdfState=createPdfViewState(file.bytes);}
    else if(inspection.draft){const model=inspection.draft;tab.session=new DocumentSession(model,{saved:true});tab.format='oex';}
    if(applicationKind&&tab.session&&tab.session.snapshot().document.kind!==applicationKind){
      tab.session.close();tab.session=undefined;tab.format=undefined;
      throw new OfficeError('unsupported','Document kind does not belong to this editor');
    }
    if(tab.session){
      delete inspection.editableWriter;delete inspection.editableSheets;delete inspection.editableSlides;delete inspection.draft;
    }
  }catch(error){if(!tabs.has(tab.id))return;const f=asFailure(error);tab.error=f;}
  finally{tab.busy=false;if(tabs.has(tab.id)){await syncTabs();await refreshSettings();if(current()===tab)render();else chrome();}}
}
function flushInputs():boolean{if(composing)return false;const focused=document.activeElement;if(focused instanceof HTMLInputElement&&focused.id==='draft-title')focused.dispatchEvent(new Event('change'));return (current()?.sheetsState?.flush?.()??true)&&(current()?.slidesState?.flush?.()??true);}
async function save(tab:Tab|undefined,saveAs=false,convertOverlay=false):Promise<boolean>{
  if(!tab||tab.busy||composing||tab.session?.saveState==='saving')return false;if(!flushInputs())return false;await syncTabs();
  if(tab.compatibility){
    const compatible=tab.compatibility;if(compatible.saving||!tab.token)return false;
    compatible.saving=true;render();
    try{
      const revision=compatible.revision,result=unwrap(await bridge.saveCompatible({format:compatible.format,documentId:tab.id,sourceToken:tab.token,bytes:compatible.bytes(tab.id),revision,contentId:tab.id+':content:'+revision,saveAs,title:tab.name}));
      if(!result)return false;
      tab.token=result.token;tab.name=result.name;compatible.markSaved();await syncTabs();await refreshSettings();notify(result.warnings?.length?'savedMaintenanceWarning':result.durability==='synced'?'savedNote':'partialDirectorySync');return true;
    }finally{compatible.saving=false;render();}
  }
  if(!tab.session){const result=unwrap(await bridge.saveCopy({documentId:tab.id,sourceToken:tab.token!}));if(!result)return false;notify(result.warnings?.length?'savedMaintenanceWarning':result.durability==='synced'?'savedNote':'partialDirectorySync');return true;}
  const session=tab.session;let ticket:SaveTicket|undefined;
  try{ticket=session.beginSave();chrome();
    if(tab.sourceOverlay&&!convertOverlay){
      if(!tab.token||!['xlsx','docx','pptx'].includes(tab.format??''))throw new OfficeError('invalid','Invalid source-overlay session');
      const bytes=new TextEncoder().encode(JSON.stringify({mode:'source-overlay',documentId:tab.id,document:ticket.document}));
      const result=unwrap(await bridge.saveCompatible({format:tab.format as 'xlsx'|'docx'|'pptx',documentId:tab.id,sourceToken:tab.token,bytes,revision:ticket.revision,contentId:ticket.contentId,saveAs,title:displayTitle(tab)}));
      if(!result){session.cancelSave(ticket);return false;}
      tab.token=result.token;tab.name=result.name;session.completeSave(ticket);tab.lastCheckpoint=ticket.contentId;
      const title=document.querySelector<HTMLInputElement>('#draft-title');if(current()===tab&&title)title.value=tab.name;
      await syncTabs();await refreshSettings();chrome();notify(result.warnings?.length?'savedMaintenanceWarning':result.durability==='synced'?'savedNote':'partialDirectorySync');return true;
    }
    const bytes=await task<Uint8Array>(tab.id+'-save','serialize',{document:ticket.document});
    const request={documentId:tab.id,sourceToken:tab.token,bytes,revision:ticket.revision,contentId:ticket.contentId,saveAs:saveAs||!!tab.recoveryCopy||convertOverlay,title:convertOverlay?displayTitle(tab).replace(/\.(docx|xlsx|pptx)$/i,'')+' - '+t('editableCopyTitle')+'.'+tab.format:displayTitle(tab),...((tab.recoveryCopy||convertOverlay)?{recoveryCopy:true as const}:{})};
    const result=unwrap(await (tab.format==='docx'?bridge.saveDocx(request):tab.format==='doc'?bridge.saveDoc(request):tab.format==='xlsx'?bridge.saveXlsx(request):tab.format==='xls'?bridge.saveXls(request):tab.format==='pptx'?bridge.savePptx(request):tab.format==='ppt'?bridge.savePpt(request):bridge.saveDraft(request)));
    if(!result){session.cancelSave(ticket);return false;}const wasCopy=!!tab.recoveryCopy||convertOverlay;tab.token=result.token;tab.name=result.name;session.completeSave(ticket);tab.lastCheckpoint=ticket.contentId;
    if(wasCopy){tab.recoveryCopy=undefined;tab.sourceOverlay=undefined;tab.originalName=undefined;tab.inspection=undefined;}
    if((tab.format==='docx'||tab.format==='doc'||tab.format==='xls'||tab.format==='xlsx'||tab.format==='pptx'||tab.format==='ppt')&&current()===tab){const title=$<HTMLInputElement>('#draft-title');if(title)title.value=tab.name;}
    await syncTabs();await refreshSettings();if(wasCopy&&current()===tab)render();else chrome();notify(result.warnings?.length?'savedMaintenanceWarning':result.durability==='synced'?'savedNote':'partialDirectorySync');return true;
  }catch(error){if(ticket&&session.saveState==='saving')session.cancelSave(ticket);if(tab.sourceOverlay&&!convertOverlay&&error instanceof OfficeError&&error.code==='unsupported'){notify('sourceOverlaySaveBlocked',true);return false;}throw error;}finally{chrome();}
}
async function closeTab(id:string):Promise<boolean>{
 if(composing){notify('finishComposition');return false;}const tab=tabs.get(id);if(!tab)return true;
 if(closingTabs.has(id)||tab.session?.saveState==='saving'||tab.compatibility?.saving){notify('working');return false;}
 if(id===active&&!flushInputs())return false;if(tab.rtdConnecting)return false;
 closingTabs.add(id);
 try{
  // While confirmation is outstanding, suspend feed polling without
  // revoking authorization. Cancel must leave the document unchanged.
  await syncTabs();const decision=unwrap(await bridge.confirmClose(id));if(decision==='cancel')return false;
  if(decision==='save'&&!await save(tab))return false;
  if((tab.session?.dirty??tab.compatibility?.dirty)&&decision==='save')return false;
  if(tab.rtd)await stopLocalRtd(tab,false);
  releaseSheetCalculation(id);cancelTask(id);for(const name of ['save','recovery','image','convert','export','print'])cancelTask(id+'-'+name);
  unwrap(await bridge.releaseDocument(id,decision==='discard'));tab.slidesState?.dispose?.();if(tab.pdfState)await disposePdfViewState(tab.pdfState);tab.session?.close();
  const wasActive=active===id,index=[...tabs.keys()].indexOf(id);tabs.delete(id);
  if(wasActive){const ids=[...tabs.keys()];active=ids[Math.min(index,ids.length-1)]??null;}
  await syncTabs();
  if(windowRole==='document'&&!closing){unwrap(await bridge.finishClose());return true;}
  // Closing a background tab must not recreate the active editor.
  if(wasActive)render();else chrome();return true;
 }finally{closingTabs.delete(id);}
}
async function closeWindow():Promise<void>{if(closing)return;closing=true;let finished=false;try{for(const id of [...tabs.keys()])if(!await closeTab(id))return;unwrap(await bridge.finishClose());finished=true;}finally{closing=false;if(!finished)await bridge.cancelWindowClose();}}
async function checkpoint(tab:Tab):Promise<void>{const session=tab.session;if(!session||!session.dirty||session.contentId===tab.lastCheckpoint||session.saveState==='saving'||tab.busy)return;const snapshot=session.snapshot(),savedMarker=session.lastSavedContentId;const bytes=await task<Uint8Array>(`${tab.id}-recovery`,'serialize',{document:snapshot.document});if(!tabs.has(tab.id)||!session.dirty||isSaving(session)||session.lastSavedContentId!==savedMarker)return;unwrap(await bridge.checkpoint({documentId:tab.id,contentId:snapshot.contentId,revision:snapshot.revision,bytes}));tab.lastCheckpoint=snapshot.contentId;}
async function restore(entry:RecoveryItem):Promise<void>{if(!settings.openInTabs||windowRole==='document'){unwrap(await bridge.restoreWindow(entry.id));return;}const result=unwrap(await bridge.recover(entry.id));const model=await task<OfficeDocument>('recover','recover',{bytes:result.bytes});await newDraft(model.kind,model);notify('recovered');}
async function action(value:MenuAction):Promise<void>{switch(value){case 'new-writer':await newDraft('writer');break;case 'new-sheets':await newDraft('sheets');break;case 'new-slides':await newDraft('slides');break;case 'open':await openDialog();break;case 'save':await save(current());break;case 'save-as':await save(current(),true);break;case 'export-pdf':await exportCurrentPdf(current());break;case 'print':await printCurrent(current());break;case 'close-tab':if(active)await closeTab(active);else await closeWindow();break;case 'undo':case 'redo':if(!composing&&current()?.compatibility){const s=current()!.compatibility!;if(value==='undo')s.undo();else s.redo();await syncTabs();render();}else if(!composing&&current()?.session){if(!flushInputs())return;const s=current()!.session!;if(s.saveState!=='saving'){if(value==='undo')s.undo();else s.redo();await syncTabs();render();}}break;case 'settings':if(composing){notify('finishComposition');break;}if(!flushInputs())return;$<HTMLSelectElement>('#theme').value=settings.theme;$<HTMLSelectElement>('#language').value=settings.language;$<HTMLSelectElement>('#region').value=settings.region;$<HTMLSelectElement>('#document-language').value=settings.documentLanguage;$<HTMLSelectElement>('#document-window-mode').value=settings.openInTabs?'tabs':'windows';$<HTMLDialogElement>('#settings-dialog').showModal();break;case 'close-window':await closeWindow();break;}}
$('#home').onclick=()=>showHome('overview');$('#workspace-nav').onclick=()=>showHome('overview');$('#open').onclick=()=>run(openDialog);$('#new-menu').onclick=()=>showHome('new');$('#recent-nav').onclick=()=>showHome('recent');$('#recovery-nav').onclick=()=>showHome('recovery');$('#settings').onclick=()=>run(()=>action('settings'));$('#about').onclick=()=>{if(composing){notify('finishComposition');return;}if(!flushInputs())return;$<HTMLDialogElement>('#about-dialog').showModal();};$('#undo').onclick=()=>run(()=>action('undo'));$('#redo').onclick=()=>run(()=>action('redo'));$('#save').onclick=()=>run(()=>save(current()));$('#save-as').onclick=()=>run(()=>save(current(),true));
$<HTMLSelectElement>('#theme').onchange=()=>run(async()=>{settings=unwrap(await bridge.updateSettings({theme:$<HTMLSelectElement>('#theme').value as PublicSettings['theme']}));applyTheme();});
$<HTMLSelectElement>('#language').onchange=()=>run(async()=>{if(composing){$<HTMLSelectElement>('#language').value=settings.language;notify('finishComposition');return;}if(!flushInputs())return;try{settings=unwrap(await bridge.updateSettings({language:$<HTMLSelectElement>('#language').value as PublicSettings['language']}));renderLocalized();}catch(error){$<HTMLSelectElement>('#language').value=settings.language;throw error;}});
$<HTMLSelectElement>('#region').onchange=()=>run(async()=>{if(composing){$<HTMLSelectElement>('#region').value=settings.region;notify('finishComposition');return;}if(!flushInputs())return;try{settings=unwrap(await bridge.updateSettings({region:$<HTMLSelectElement>('#region').value as PublicSettings['region']}));renderLocalized();}catch(error){$<HTMLSelectElement>('#region').value=settings.region;throw error;}});
$<HTMLSelectElement>('#document-language').onchange=()=>run(async()=>{try{settings=unwrap(await bridge.updateSettings({documentLanguage:$<HTMLSelectElement>('#document-language').value as PublicSettings['documentLanguage']}));}catch(error){$<HTMLSelectElement>('#document-language').value=settings.documentLanguage;throw error;}});
$<HTMLSelectElement>('#document-window-mode').onchange=()=>run(async()=>{
 settings=unwrap(await bridge.updateSettings({openInTabs:$<HTMLSelectElement>('#document-window-mode').value==='tabs'}));
});
bridge.onSettings(value=>{
 const changed=settings.language!==value.language||settings.region!==value.region;
 settings=value;applyTheme();
 if(changed&&!composing&&flushInputs())renderLocalized();else if(!current())recent();
});
window.addEventListener('focus',()=>{if(document.body.dataset.ready==='true'&&!current()&&windowRole==='home')run(refreshSettings);});
$('#clear-recent').onclick=()=>run(async()=>{settings=unwrap(await bridge.updateSettings({clearRecent:true}));recent();notify('clearDone');});
matchMedia('(prefers-color-scheme:dark)').addEventListener('change',applyTheme);
document.addEventListener('dragover',event=>{event.preventDefault();if(event.dataTransfer?.types.includes('Files'))$('#content').classList.add('file-drag');});document.addEventListener('dragleave',event=>{if(!event.relatedTarget)$('#content').classList.remove('file-drag');});
document.addEventListener('drop',event=>{event.preventDefault();$('#content').classList.remove('file-drag');const files=event.dataTransfer?.files;if(files?.length===1)run(async()=>{const file=unwrap(await bridge.openDroppedFile(files[0]!));if(file)await openFile(file);});else if(files?.length)notify('oneDroppedFile',true);});
bridge.onAction(value=>run(()=>action(value)));bridge.onFile(file=>run(()=>openFile(file)));
let checkpointSweepRunning=false;
setInterval(()=>run(async()=>{
  if(checkpointSweepRunning)return;
  checkpointSweepRunning=true;
  try{
    // Keep at most one recovery task active; all dirty tabs can checkpoint in one
    // interval without exhausting the shared four-worker budget.
    for(const tab of [...tabs.values()]){
      if(tasks.size>=4)break;
      try{await checkpoint(tab);}catch(error){
        const failure=asFailure(error);
        if(failure.code==='cancelled'||failure.code==='conflict'&&!tab.session?.dirty)continue;
        errorMessage(error);
      }
    }
  }finally{checkpointSweepRunning=false;}
}),30_000);
run(async()=>{const initial=unwrap(await bridge.initialize());settings=initial.settings;windowRole=initial.windowRole;applicationKind=initial.applicationKind;document.documentElement.dataset.windowRole=windowRole;systemLocales=initial.systemLocales;document.documentElement.dataset.platform=initial.platform;appVersion=initial.appVersion;$('#product-version').textContent=appVersion;$('#footer-version').textContent=officeEditorName(applicationKind)+' · '+appVersion;$('#about-version').textContent=appVersion;fillLocaleSelects();recoveryItems=initial.recovery.entries;corruptRecovery=initial.recovery.corrupt;const shortcut=document.querySelector('kbd');if(shortcut)shortcut.textContent=initial.platform==='darwin'?'⌘ O':'Ctrl O';render();
  const launch=initial.initial;
  try{if(launch?.kind==='file')await openFile(launch.file);
  else if(launch?.kind==='new')await newDraft(launch.request.kind,undefined,launch.request.format,true);
  else if(launch?.kind==='recovery'){const model=await task<OfficeDocument>('recover','recover',{bytes:launch.bytes});await newDraft(model.kind,model,'oex',true);notify('recovered');}
  }finally{document.body.dataset.ready='true';unwrap(await bridge.ready());}
});
