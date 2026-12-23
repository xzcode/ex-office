// SPDX-License-Identifier: MIT
import {
 availableFormulaFunctions,FORMULA_FUNCTION_CATEGORIES,formulaFunctionInputName,
 getFormulaAssistance,completeFormulaFunction,insertFormulaFunction,cycleFormulaReferences,
 formulaSeparators,localizeFormula,isLegacyFormulaFunction,
 type FormulaFunctionCategory,type FormulaFunctionInfo,type FormulaAssistance,type FormulaTextEdit
} from '@office-ex/sheets';
import type {MessageKey} from '@office-ex/i18n';
interface FormulaAssistantHost{
 readonly root:HTMLElement;readonly inputs:readonly HTMLInputElement[];readonly format?:'xls'|'xlsx'|'oex';
 t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;
 options():{mode:'canonical'|'regional';locale:string};composing():boolean;
}
const categoryKeys:Record<FormulaFunctionCategory,MessageKey>={math:'formulaCategoryMath',statistical:'formulaCategoryStatistical',logical:'formulaCategoryLogical',lookup:'formulaCategoryLookup',text:'formulaCategoryText',information:'formulaCategoryInformation',date:'formulaCategoryDate'};
const scopeKey=(f:FormulaFunctionInfo):MessageKey=>f.scope==='lookup-linear'?'formulaScopeLookup':f.scope==='date-serial'?'formulaScopeDate':'formulaScopeBasic';
const element=<K extends keyof HTMLElementTagNameMap>(tag:K,text?:string,className?:string):HTMLElementTagNameMap[K]=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(className)n.className=className;return n;};

/** View-only editing assistance. The ordinary worksheet transaction owns commit/undo. */
export function installFormulaAssistance(host:FormulaAssistantHost){
 const {t,root,inputs}=host,panel=element('div',undefined,'sheets-formula-assistance');panel.id='sheets-formula-assistance';panel.hidden=true;
 const suggestions=element('div',undefined,'sheets-function-suggestions');suggestions.id='sheets-function-suggestions';suggestions.setAttribute('role','listbox');suggestions.setAttribute('aria-label',t('formulaSuggestions'));
 const help=element('div',undefined,'sheets-function-help');help.id='sheets-function-help';help.setAttribute('role','status');help.setAttribute('aria-live','polite');
 const keyboard=element('small',t('formulaShortcutHelp'),'sheets-function-keyboard');
 panel.append(suggestions,help,keyboard);root.append(panel);
 let active:HTMLInputElement|undefined,state:FormulaAssistance={},selected=0,suppressed='',library:HTMLDialogElement|undefined;
 const allowed=(name:string)=>host.format!=='xls'||isLegacyFormulaFunction(name);
 const fingerprint=(input:HTMLInputElement)=>input.id+'\0'+input.value+'\0'+input.selectionStart+'\0'+input.selectionEnd;
 const signature=(info:FormulaFunctionInfo,name:string,argument?:number)=>{
  const line=element('code');line.dir='ltr';line.append(document.createTextNode(name+'('));
  const separator=host.options().mode==='regional'?formulaSeparators(host.options().locale).argument:',';
  for(const [index,param] of info.parameters.entries()){
   if(index)line.append(document.createTextNode(separator+' '));
   const last=index===info.parameters.length-1;
   line.append(element(argument!==undefined&&(index===argument||last&&argument>=index)?'strong':'span',param));
  }
  line.append(document.createTextNode(')'));return line;
 };
 function hide(suppress=false){if(suppress&&active)suppressed=fingerprint(active);panel.hidden=true;for(const input of inputs){input.setAttribute('aria-expanded','false');input.removeAttribute('aria-activedescendant');}}
 function position(input:HTMLInputElement){
  const box=input.getBoundingClientRect(),width=Math.max(240,Math.min(560,window.innerWidth-24));panel.style.width=width+'px';
  const left=Math.max(8,Math.min(box.left,window.innerWidth-width-8));panel.style.left=left+'px';panel.style.top=Math.min(window.innerHeight-40,box.bottom+3)+'px';
  const height=panel.getBoundingClientRect().height;if(box.bottom+height+12>window.innerHeight&&box.top>height+8)panel.style.top=(box.top-height-3)+'px';
 }
 function update(input:HTMLInputElement){
  if(library||host.composing()||input.readOnly||input.hidden||!root.isConnected||document.activeElement!==input){hide();return;}
  if(suppressed===fingerprint(input)){hide();return;}
  const next=getFormulaAssistance(input.value,input.selectionStart??input.value.length,host.options());
  if(next.completion){const items=next.completion.items.filter(c=>allowed(c.info.name));state={...next,completion:items.length?{...next.completion,items}:undefined};}else state=next;
  const previous=active;active=input;
  if(previous!==input)selected=0;
  const items=state.completion?.items??[];selected=Math.max(0,Math.min(selected,items.length-1));
  suggestions.replaceChildren();suggestions.hidden=!items.length;
  for(const [index,item] of items.entries()){
   const option=element('button',undefined,'sheets-function-suggestion');option.type='button';option.tabIndex=-1;option.id='sheets-function-option-'+index;
   option.setAttribute('role','option');option.setAttribute('aria-selected',String(index===selected));option.dataset.function=item.info.name;
   option.append(element('strong',item.name),element('small',t(categoryKeys[item.info.category])));
   // Preserve the input and its unfinished draft until the click is consumed.
   option.onpointerdown=event=>event.preventDefault();option.onmousedown=event=>event.preventDefault();
   option.onclick=()=>applyCompletion(input,item.name);suggestions.append(option);
  }
  help.replaceChildren();
  if(state.call){const {info,name,argument}=state.call;help.append(signature(info,name,argument));
   const parameter=info.parameters[Math.min(argument,info.parameters.length-1)];if(parameter)help.append(element('span',t('formulaParameterCurrent',{index:argument+1,name:parameter})));
  }else if(items[selected]){const item=items[selected]!;help.append(signature(item.info,item.name));}
  else if(state.unknownFunction)help.append(element('span',t('formulaUnsupported',{name:state.unknownFunction}),'formula-unsupported'));
  help.hidden=!help.childElementCount;keyboard.hidden=!items.length;
  panel.hidden=!items.length&&!state.call&&!state.unknownFunction;
  if(panel.hidden){hide();return;}
  input.setAttribute('aria-expanded',String(!!items.length));
  if(items.length)input.setAttribute('aria-activedescendant','sheets-function-option-'+selected);else input.removeAttribute('aria-activedescendant');
  position(input);suggestions.querySelector<HTMLElement>('[aria-selected=true]')?.scrollIntoView({block:'nearest'});
 }
 function apply(input:HTMLInputElement,edit:FormulaTextEdit){
  input.focus();input.value=edit.source;input.setSelectionRange(edit.selectionStart,edit.selectionEnd);suppressed='';selected=0;
  input.dispatchEvent(new Event('input',{bubbles:true}));update(input);
 }
 function applyCompletion(input:HTMLInputElement,name:string){const edit=completeFormulaFunction(input.value,input.selectionStart??input.value.length,name,host.options());if(edit)apply(input,edit);}
 function keydown(input:HTMLInputElement,event:KeyboardEvent):boolean{
  if(event.isComposing||host.composing()||input.readOnly)return false;
  const toggle=event.key==='F4'&&!event.altKey&&!event.ctrlKey&&!event.metaKey||event.metaKey&&!event.ctrlKey&&!event.altKey&&!event.shiftKey&&event.key.toLowerCase()==='t';
  if(toggle){const edit=cycleFormulaReferences(input.value,input.selectionStart??input.value.length,input.selectionEnd??input.value.length);if(!edit)return false;event.preventDefault();event.stopPropagation();apply(input,edit);return true;}
  const items=state.completion?.items??[];
  if(active===input&&!panel.hidden){
   if(event.key==='Escape'){event.preventDefault();event.stopPropagation();hide(true);return true;}
   if(items.length&&!event.ctrlKey&&!event.altKey&&!event.metaKey&&!event.shiftKey){
    if(event.key==='ArrowDown'||event.key==='ArrowUp'){event.preventDefault();event.stopPropagation();selected=(selected+(event.key==='ArrowDown'?1:-1)+items.length)%items.length;update(input);return true;}
    if(event.key==='Tab'){event.preventDefault();event.stopPropagation();applyCompletion(input,items[selected]!.name);return true;}
   }
  }
  return false;
 }
 function openLibrary(input:HTMLInputElement){
  if(library||host.composing()||input.readOnly)return;
  active=input;hide();const source=input.value,start=input.selectionStart??source.length,end=input.selectionEnd??start;
  const dialog=element('dialog',undefined,'sheets-function-dialog');dialog.id='sheets-function-dialog';library=dialog;
  const title=element('h2',t('formulaInsertFunction'));title.id='sheets-function-title';dialog.setAttribute('aria-labelledby',title.id);
  const search=element('input');search.id='sheets-function-search';search.type='search';search.autocomplete='off';search.placeholder=t('formulaSearchFunctions');search.setAttribute('aria-label',t('formulaSearchFunctions'));
  const category=element('select');category.id='sheets-function-category';category.setAttribute('aria-label',t('formulaCategoryAll'));
  const all=element('option',t('formulaCategoryAll'));all.value='';category.append(all);
  for(const value of FORMULA_FUNCTION_CATEGORIES){const option=element('option',t(categoryKeys[value]));option.value=value;category.append(option);}
  const fields=element('div',undefined,'sheets-function-fields');fields.append(search,category);
  const list=element('select');list.id='sheets-function-list';list.size=9;list.setAttribute('aria-label',t('formulaSuggestions'));
  const details=element('div',undefined,'sheets-function-details');details.id='sheets-function-details';
  const body=element('div',undefined,'sheets-function-body');body.append(list,details);
  const count=element('p',undefined,'muted');count.id='sheets-function-count';count.setAttribute('role','status');
  const actions=element('div',undefined,'sheets-function-actions');
  const insert=element('button',t('formulaInsertFunction'));insert.id='sheets-function-insert';insert.type='button';
  const close=element('button',t('cancel'));close.id='sheets-function-close';close.type='button';actions.append(insert,close);
  const available=availableFormulaFunctions().filter(f=>allowed(f.name));let matches:readonly FormulaFunctionInfo[]=[];
  const selectInfo=()=>matches.find(f=>f.name===list.value);
  function show(){
   const info=selectInfo();insert.disabled=!info;details.replaceChildren();if(!info){details.append(element('p',t('formulaNoFunctions')));return;}
   details.append(element('h3',info.name),element('span',t(categoryKeys[info.category]),'sheets-function-category'),element('h4',t('formulaSyntax')),signature(info,formulaFunctionInputName(info.name,host.options())));
   let example=info.example;if(host.options().mode==='regional'){try{example=localizeFormula(example,host.options().locale);}catch{/* Preserve the canonical example if unsupported syntax is encountered. */}}
   const sample=element('code',example);sample.dir='ltr';details.append(element('h4',t('formulaExample')),sample,element('p',t('formulaPartialSupport'),'sheets-function-scope-title'),element('p',t(scopeKey(info)),'muted'));
  }
  function filter(){const query=search.value.trim().toUpperCase(),selectedName=list.value;
   matches=available.filter(f=>(!category.value||f.category===category.value)&&(!query||f.name.includes(query)||formulaFunctionInputName(f.name,host.options()).includes(query)));
   list.replaceChildren();for(const info of matches){const option=element('option',formulaFunctionInputName(info.name,host.options()));option.value=info.name;list.append(option);}
   if(matches.some(f=>f.name===selectedName))list.value=selectedName;else if(matches[0])list.value=matches[0].name;
   count.textContent=t('formulaFunctionCount',{count:matches.length});show();
  }
  function finish(edit?:FormulaTextEdit){dialog.close();dialog.remove();library=undefined;input.focus();input.setSelectionRange(start,end);if(edit)apply(input,edit);else hide(true);}
  insert.onclick=()=>{const info=selectInfo();if(!info)return;const edit=insertFormulaFunction(source,start,end,info.name,host.options());if(edit)finish(edit);};
  close.onclick=()=>finish();dialog.oncancel=event=>{event.preventDefault();finish();};dialog.onkeydown=event=>{event.stopPropagation();if(event.key==='Enter'&&!event.isComposing){event.preventDefault();insert.click();}};
  search.oninput=filter;category.onchange=filter;list.onchange=show;list.ondblclick=()=>insert.click();
  dialog.append(title,fields,body,count);if(host.format==='xls')dialog.append(element('p',t('formulaLegacyScope'),'muted'));dialog.append(element('small',t('formulaReferenceHelp')),actions);
  root.append(dialog);filter();dialog.showModal();search.focus();
 }
 for(const input of inputs){
  input.setAttribute('role','combobox');input.setAttribute('aria-autocomplete','list');input.setAttribute('aria-haspopup','listbox');input.setAttribute('aria-controls',suggestions.id);input.setAttribute('aria-expanded','false');
  input.addEventListener('input',()=>{suppressed='';selected=0;update(input);});
  input.addEventListener('click',()=>update(input));input.addEventListener('focus',()=>update(input));input.addEventListener('select',()=>update(input));
  input.addEventListener('keyup',event=>{if(!['Escape','Tab','Enter','ArrowUp','ArrowDown'].includes(event.key))update(input);});
  input.addEventListener('compositionstart',()=>hide());input.addEventListener('compositionend',()=>queueMicrotask(()=>update(input)));
  input.addEventListener('blur',event=>{if(event.relatedTarget instanceof Node&&panel.contains(event.relatedTarget))return;hide();});
 }
 root.addEventListener('scroll',event=>{if(event.target!==suggestions)hide();},true);
 return{keydown,update,hide,openLibrary};
}
