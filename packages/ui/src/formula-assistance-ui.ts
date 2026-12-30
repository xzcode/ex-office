// SPDX-License-Identifier: MIT
import {
 availableFormulaFunctions,FORMULA_FUNCTION_CATEGORIES,formulaFunctionInputName,
 getFormulaAssistance,completeFormulaFunction,cycleFormulaReferences,
 createFunctionArgumentDraft,buildFunctionArguments,changeFunctionArgumentCount,functionArgumentSchema,functionArgumentFields,
 type FunctionArgumentDraft,type FunctionArgumentKind,
 formulaSeparators,localizeFormula,isLegacyFormulaFunction,
 type FormulaFunctionCategory,type FormulaFunctionInfo,type FormulaAssistance,type FormulaTextEdit
} from '@office-ex/sheets';
import type {MessageKey} from '@office-ex/i18n';
export interface FormulaArgumentValuePreview {
 readonly state:'valid'|'error'|'unsupported'|'stale'|'empty';
 readonly text:string;
 readonly valueType?:'number'|'string'|'boolean'|'blank'|'error'|'range'|'array';
 readonly rows?:number;readonly columns?:number;
}
export interface FormulaArgumentPreviewRequest {
 /** All formula sources use the current canonical/regional input mode. */
 readonly source:string;readonly functionSource:string;
 /** Expressions without a leading equals sign; omitted arguments are empty. */
 readonly arguments:readonly string[];
}
export interface FormulaArgumentPreview {
 readonly formula:FormulaArgumentValuePreview;
 readonly function:FormulaArgumentValuePreview;
 readonly arguments:readonly FormulaArgumentValuePreview[];
}
export interface FormulaArgumentSession {
 preview(request:FormulaArgumentPreviewRequest):FormulaArgumentPreview|Promise<FormulaArgumentPreview>;
 commit(source:string):boolean|Promise<boolean>;
 pickRange(callbacks:{change(reference:string):void;finish():void;cancel():void}):()=>void;
 close(committed:boolean,disposed?:boolean):void;
}
export type FormulaInputElement=HTMLInputElement|HTMLTextAreaElement;
export interface FormulaAssistantHost{
 readonly root:HTMLElement;readonly inputs:readonly FormulaInputElement[];readonly format?:'xls'|'xlsx'|'oex';
 t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;
 options():{mode:'canonical'|'regional';locale:string};composing():boolean;
 beginArguments():FormulaArgumentSession;
}
const categoryKeys:Record<FormulaFunctionCategory,MessageKey>={math:'formulaCategoryMath',statistical:'formulaCategoryStatistical',logical:'formulaCategoryLogical',lookup:'formulaCategoryLookup',text:'formulaCategoryText',information:'formulaCategoryInformation',date:'formulaCategoryDate',financial:'formulaCategoryFinancial',engineering:'formulaCategoryEngineering',database:'formulaCategoryDatabase',cube:'formulaCategoryCube'};
const scopeKeys:Record<string,MessageKey>={'lookup-linear':'formulaScopeLookup','lookup-search':'formulaScopeLookup','date-serial':'formulaScopeDate','dynamic-array':'formulaScopeArray',lexical:'formulaScopeLexical','local-data':'formulaScopeLocalData'};
const scopeKey=(f:FormulaFunctionInfo):MessageKey=>scopeKeys[f.scope]??'formulaScopeBasic';
const argumentKindKeys:Record<FunctionArgumentKind,MessageKey>={value:'formulaArgumentsTypeValue',number:'formulaArgumentsTypeNumber','number-range':'formulaArgumentsTypeNumberRange',text:'formulaArgumentsTypeText',logical:'formulaArgumentsTypeLogical','range-array':'formulaArgumentsTypeRangeArray',criterion:'formulaArgumentsTypeCriterion',date:'formulaArgumentsTypeDate',name:'formulaArgumentsTypeName',expression:'formulaArgumentsTypeExpression'};
const element=<K extends keyof HTMLElementTagNameMap>(tag:K,text?:string,className?:string):HTMLElementTagNameMap[K]=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(className)n.className=className;return n;};

/** View-only editing assistance. The ordinary worksheet transaction owns commit/undo. */
export function installFormulaAssistance(host:FormulaAssistantHost){
 const {t,root,inputs}=host,panel=element('div',undefined,'sheets-formula-assistance');panel.id='sheets-formula-assistance';panel.hidden=true;
 const suggestions=element('div',undefined,'sheets-function-suggestions');suggestions.id='sheets-function-suggestions';suggestions.setAttribute('role','listbox');suggestions.setAttribute('aria-label',t('formulaSuggestions'));
 const help=element('div',undefined,'sheets-function-help');help.id='sheets-function-help';help.setAttribute('role','status');help.setAttribute('aria-live','polite');
 const keyboard=element('small',t('formulaShortcutHelp'),'sheets-function-keyboard');
 panel.append(suggestions,help,keyboard);root.append(panel);
 let active:FormulaInputElement|undefined,state:FormulaAssistance={},selected=0,suppressed='',library:HTMLDialogElement|undefined,disposeLibrary:(()=>void)|undefined,disposed=false;
 const allowed=(name:string)=>host.format!=='xls'||isLegacyFormulaFunction(name);
 const fingerprint=(input:FormulaInputElement)=>input.id+'\0'+input.value+'\0'+input.selectionStart+'\0'+input.selectionEnd;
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
 function position(input:FormulaInputElement){
  const box=input.getBoundingClientRect(),width=Math.max(240,Math.min(560,window.innerWidth-24));panel.style.width=width+'px';
  const left=Math.max(8,Math.min(box.left,window.innerWidth-width-8));panel.style.left=left+'px';panel.style.top=Math.min(window.innerHeight-40,box.bottom+3)+'px';
  const height=panel.getBoundingClientRect().height;if(box.bottom+height+12>window.innerHeight&&box.top>height+8)panel.style.top=(box.top-height-3)+'px';
 }
 function update(input:FormulaInputElement){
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
 function apply(input:FormulaInputElement,edit:FormulaTextEdit){
  input.focus();input.value=edit.source;input.setSelectionRange(edit.selectionStart,edit.selectionEnd);suppressed='';selected=0;
  input.dispatchEvent(new Event('input',{bubbles:true}));update(input);
 }
 function applyCompletion(input:FormulaInputElement,name:string){const edit=completeFormulaFunction(input.value,input.selectionStart??input.value.length,name,host.options());if(edit)apply(input,edit);}
 function keydown(input:FormulaInputElement,event:KeyboardEvent):boolean{
  if(event.isComposing||host.composing()||input.readOnly)return false;
  if(event.key==='F3'&&event.shiftKey&&!event.altKey&&!event.ctrlKey&&!event.metaKey){event.preventDefault();event.stopPropagation();openLibrary(input);return true;}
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
 function openLibrary(input:FormulaInputElement){
  if(disposed||library||host.composing()||input.readOnly)return;
  active=input;hide();const source=input.value,start=input.selectionStart??source.length,end=input.selectionEnd??start;
  const session=host.beginArguments(),dialog=element('dialog',undefined,'sheets-function-dialog');dialog.id='sheets-function-dialog';library=dialog;
  type Frame={draft:FunctionArgumentDraft;parentArgument?:number};
  const frames:Frame[]=[];let ended=false,committing=false,composing=false,previewId=0,previewTimer:ReturnType<typeof setTimeout>|undefined,rangeStop:(()=>void)|undefined,picker:HTMLElement|undefined,afterComposition=()=>{};
  const current=()=>frames.at(-1)!;
  const updateValue=(index:number,value:string)=>{const frame=current(),values=[...frame.draft.values],supplied=[...frame.draft.supplied];values[index]=value;supplied[index]=value.trim()!=='';frame.draft={...frame.draft,values,supplied};};
  const stopPreview=()=>{previewId++;if(previewTimer!==undefined){clearTimeout(previewTimer);previewTimer=undefined;}};
  function finish(committed=false,disposing=false){
   if(ended)return;ended=true;stopPreview();rangeStop?.();rangeStop=undefined;picker?.remove();picker=undefined;
   dialog.close();dialog.remove();library=undefined;disposeLibrary=undefined;session.close(committed,disposing);
   if(!committed&&!disposing&&input.isConnected){input.focus({preventScroll:true});input.setSelectionRange(start,end);hide(true);}
  }
  disposeLibrary=()=>finish(false,true);
  const button=(key:MessageKey,id:string,action:()=>void)=>{const b=element('button',t(key));b.type='button';b.id=id;b.onclick=()=>{if(!composing&&!host.composing()&&!committing)action();};return b;};
  function fullSource(localSource:string):string{
   let result=localSource;
   for(let at=frames.length-2;at>=0;at--){const frame=frames[at]!,index=frames[at+1]!.parentArgument!,values=[...frame.draft.values],supplied=[...frame.draft.supplied];values[index]=result.slice(1);supplied[index]=true;result=buildFunctionArguments({...frame.draft,values,supplied},host.options()).source;}
   return result;
  }
  const previewText=(value:FormulaArgumentValuePreview|undefined)=>!value||value.state==='empty'?t('formulaArgumentsOmitted'):value.state==='unsupported'?t('formulaArgumentsPreviewUnsupported'):value.state==='stale'?t('formulaArgumentsPreviewStale'):value.valueType==='blank'&&value.text===''?t('formulaArgumentsBlank'):value.text;
  function pickRange(index:number){
   if(picker||rangeStop||composing||host.composing()||committing)return;
   stopPreview();const before=current().draft.values[index]??'',supplied=current().draft.supplied[index]??false;
   dialog.close();const compact=element('div',undefined,'sheets-function-range-picker');compact.id='sheets-function-range-picker';compact.setAttribute('role','dialog');compact.setAttribute('aria-label',t('formulaArgumentsPickRange'));picker=compact;
   const ref=element('input');ref.id='sheets-function-range-reference';ref.value=before;ref.dir='ltr';ref.setAttribute('aria-label',t('formulaArgumentsPickRange'));
   const help=element('small',t('formulaArgumentsRangeHelp'));
   let returned=false;
   const restore=(accept:boolean)=>{
    if(returned||ended)return;returned=true;rangeStop?.();rangeStop=undefined;compact.remove();picker=undefined;
    if(accept)updateValue(index,ref.value);else{updateValue(index,before);const flags=[...current().draft.supplied];flags[index]=supplied;current().draft={...current().draft,supplied:flags};}
    renderArguments(index);dialog.showModal();dialog.querySelector<HTMLInputElement>('#sheets-function-arg-'+index)?.focus();
   };
   compact.append(element('strong',t('formulaArgumentsPickRange')),ref,button('formulaArgumentsRangeDone','sheets-function-range-done',()=>restore(true)),button('formulaArgumentsRangeCancel','sheets-function-range-cancel',()=>restore(false)),help);root.append(compact);
   compact.onkeydown=event=>{event.stopPropagation();if(event.isComposing||composing)return;if(event.key==='Enter'){event.preventDefault();restore(true);}else if(event.key==='Escape'){event.preventDefault();restore(false);}};
   compact.addEventListener('compositionstart',()=>{composing=true;});compact.addEventListener('compositionend',()=>{composing=false;});
   const cleanup=session.pickRange({change:reference=>{if(!returned&&!ended)ref.value=reference;},finish:()=>restore(true),cancel:()=>restore(false)});
   if(returned||ended)cleanup();else rangeStop=cleanup;
  }
  function renderArguments(focusIndex?:number){
   stopPreview();dialog.classList.add('sheets-arguments-dialog');dialog.replaceChildren();
   const frame=current(),schema=functionArgumentSchema(frame.draft.call.canonicalName)!;
   const heading=element('h2',t('formulaArgumentsTitle'));heading.id='sheets-function-title';dialog.setAttribute('aria-labelledby',heading.id);
   const functionName=element('code',frame.draft.call.name,'sheets-function-current-name');functionName.dir='ltr';
   const intro=element('p',t('formulaArgumentsHelp'),'muted');
   const fields=element('div',undefined,'sheets-function-arguments');fields.id='sheets-function-arguments';
   const definitions=functionArgumentFields(schema.name,frame.draft.values.length),argumentOutputs:HTMLOutputElement[]=[];
   const status=element('p',undefined,'sheets-function-arguments-status');status.id='sheets-function-arguments-status';status.setAttribute('role','status');
   const formulaText=element('code',undefined,'sheets-function-formula-preview');formulaText.id='sheets-function-formula-preview';formulaText.dir='ltr';
   const results=element('div',undefined,'sheets-function-preview-results'),functionResult=element('output'),formulaResult=element('output');
   functionResult.id='sheets-function-result';formulaResult.id='sheets-function-formula-result';
   for(const [key,result] of [['formulaArgumentsResult',functionResult],['formulaArgumentsFormulaResult',formulaResult]] as const){const label=element('label');label.append(element('span',t(key)),result);results.append(label);}
   const actions=element('div',undefined,'sheets-function-actions');
   const cancel=button('cancel','sheets-function-close',()=>finish(false));
   const applyButton=button(frames.length>1?'formulaArgumentsUse':'formulaArgumentsApply','sheets-function-arguments-apply',()=>{void applyArguments();});
   if(frames.length>1)actions.append(button('formulaArgumentsBack','sheets-function-arguments-back',()=>{frames.pop();renderArguments();}));
   actions.append(cancel,applyButton);
   const showIssue=()=>{
    const built=buildFunctionArguments(frame.draft,host.options()),issue=built.issues[0];formulaText.textContent=fullSource(built.source);
    for(const [index,field] of definitions.entries()){const input=fields.querySelector<HTMLInputElement>('#sheets-function-arg-'+index);input?.setAttribute('aria-invalid',String(built.issues.some(i=>i.index===index)));if(input)input.required=field.required;}
    applyButton.disabled=committing||built.issues.length>0;
    status.textContent=!issue?'':issue.kind==='required'?t('formulaArgumentsRequiredError',{name:definitions[issue.index!]?.name??String(issue.index!+1)}):issue.kind==='syntax'&&issue.index!==undefined?t('formulaArgumentsSyntaxError',{name:definitions[issue.index]?.name??String(issue.index+1)}):t(issue.kind==='name'?'formulaArgumentsNameError':issue.kind==='any-required'?'formulaArgumentsAnyError':issue.kind==='arity'?'formulaArgumentsArityError':'formulaArgumentsFormulaError');
    return built;
   };
   function refresh(){
    const built=showIssue();stopPreview();if(composing||ended||rangeStop)return;
    const requestId=previewId;functionResult.textContent=formulaResult.textContent=t('formulaArgumentsPreviewBusy');
    functionResult.dataset.state=formulaResult.dataset.state='stale';
    for(const [index,output] of argumentOutputs.entries()){const present=!!built.arguments[index]?.trim();output.textContent=t(present?'formulaArgumentsPreviewBusy':'formulaArgumentsOmitted');output.dataset.state=present?'stale':'empty';delete output.dataset.valueType;}
    previewTimer=setTimeout(()=>{
     previewTimer=undefined;
     const request:FormulaArgumentPreviewRequest={source:fullSource(built.source),functionSource:built.functionSource,arguments:built.arguments};
     void Promise.resolve().then(()=>session.preview(request)).then(preview=>{
      if(ended||requestId!==previewId||current()!==frame||picker)return;
      for(const [index,output] of argumentOutputs.entries()){const value=preview.arguments[index];output.textContent=previewText(value);output.dataset.state=value?.state??'empty';if(value?.valueType)output.dataset.valueType=value.valueType;else delete output.dataset.valueType;}
      functionResult.textContent=built.issues.length?t('formulaArgumentsFormulaError'):previewText(preview.function);functionResult.dataset.state=built.issues.length?'invalid':preview.function.state;
      formulaResult.textContent=built.issues.length?t('formulaArgumentsFormulaError'):previewText(preview.formula);formulaResult.dataset.state=built.issues.length?'invalid':preview.formula.state;
     }).catch(()=>{if(ended||requestId!==previewId)return;for(const output of [...argumentOutputs,functionResult,formulaResult]){output.textContent=t('formulaArgumentsPreviewUnsupported');output.dataset.state='unsupported';delete output.dataset.valueType;}});
    },80);
   }
   async function applyArguments(){
    if(committing||composing||host.composing()||ended)return;
    const built=showIssue();if(built.issues.length)return;
    if(frames.length>1){const index=frame.parentArgument!;frames.pop();updateValue(index,built.source.slice(1));renderArguments(index);return;}
    committing=true;const disabled=[...dialog.querySelectorAll<HTMLInputElement|HTMLButtonElement>('input,button')].map(control=>({control,disabled:control.disabled}));
    for(const {control} of disabled)control.disabled=true;dialog.setAttribute('aria-busy','true');
    try{if(await session.commit(built.source)){finish(true);return;}status.textContent=t('formulaArgumentsConflict');}
    catch{status.textContent=t('formulaArgumentsConflict');}
    committing=false;dialog.removeAttribute('aria-busy');for(const item of disabled)item.control.disabled=item.disabled;
   }
   for(const [index,field] of definitions.entries()){
    const row=element('div',undefined,'sheets-function-argument-row');row.dataset.argument=String(index);
    const label=element('label');label.htmlFor='sheets-function-arg-'+index;label.append(element(field.required?'strong':'span',field.name),element('small',t(field.required?'formulaArgumentsRequired':'formulaArgumentsOptional')));
    const input=element('input');input.id='sheets-function-arg-'+index;input.value=frame.draft.values[index]??'';input.autocomplete='off';input.spellcheck=false;input.dir='ltr';input.setAttribute('aria-describedby',input.id+'-type');
    const controls=element('div',undefined,'sheets-function-argument-controls');
    const range=button('formulaArgumentsPickRange','sheets-function-arg-range-'+index,()=>pickRange(index));range.className='sheets-function-argument-tool';
    const nested=button('formulaArgumentsNested','sheets-function-arg-nested-'+index,()=>{
     const local='='+input.value,from=(input.selectionStart??input.value.length)+1,to=(input.selectionEnd??input.value.length)+1;
     const existing=createFunctionArgumentDraft(local,from,to,undefined,host.options());
     if(existing){frames.push({draft:existing,parentArgument:index});renderArguments();}else renderLibrary({source:local,start:from,end:to,parentArgument:index});
    });nested.className='sheets-function-argument-tool';nested.textContent='ƒx';nested.title=t('formulaArgumentsNested');nested.setAttribute('aria-label',t('formulaArgumentsNested'));
    range.textContent='↗';range.title=t('formulaArgumentsPickRange');range.setAttribute('aria-label',t('formulaArgumentsPickRange'));range.disabled=field.kind==='name';nested.disabled=field.kind==='name';
    controls.append(input,range,nested);
    const hint=element('small',t(argumentKindKeys[field.kind])+(field.defaultValue===undefined?'':' · '+t('formulaArgumentsDefault',{value:field.defaultValue})),'sheets-function-argument-type');hint.id=input.id+'-type';
    const value=element('output');value.id='sheets-function-arg-value-'+index;value.setAttribute('aria-label',t('formulaArgumentValue',{name:field.name}));value.textContent=t('formulaArgumentsOmitted');argumentOutputs.push(value);
    row.append(label,controls,hint,value);fields.append(row);
    input.oninput=()=>{updateValue(index,input.value);refresh();};
    input.onkeydown=event=>{
     if(event.isComposing||composing)return;
     const toggle=event.key==='F4'&&!event.altKey&&!event.ctrlKey&&!event.metaKey||event.metaKey&&!event.ctrlKey&&!event.altKey&&!event.shiftKey&&event.key.toLowerCase()==='t';
     if(toggle){const edit=cycleFormulaReferences('='+input.value,(input.selectionStart??input.value.length)+1,(input.selectionEnd??input.value.length)+1);if(edit){event.preventDefault();event.stopPropagation();input.value=edit.source.slice(1);input.setSelectionRange(Math.max(0,edit.selectionStart-1),Math.max(0,edit.selectionEnd-1));updateValue(index,input.value);refresh();}}
    };
   }
   if(!definitions.length)fields.append(element('p',t('formulaArgumentsNoArguments'),'muted'));
   if(schema.repeat){const many=schema.repeat.names.length>1,add=button(many?'formulaArgumentsAddGroup':'formulaArgumentsAdd','sheets-function-arguments-add',()=>{frame.draft=changeFunctionArgumentCount(frame.draft,true);renderArguments();}),remove=button(many?'formulaArgumentsRemoveGroup':'formulaArgumentsRemove','sheets-function-arguments-remove',()=>{frame.draft=changeFunctionArgumentCount(frame.draft,false);renderArguments();});
    add.disabled=changeFunctionArgumentCount(frame.draft,true)===frame.draft;remove.disabled=changeFunctionArgumentCount(frame.draft,false)===frame.draft;const more=element('div',undefined,'sheets-function-argument-count');more.append(add,remove);fields.append(more);
   }
   dialog.append(heading,functionName,intro,fields,formulaText,results,status,element('small',t('formulaArgumentsPreviewOnly'),'muted'),actions);
   dialog.onkeydown=event=>{event.stopPropagation();if(event.isComposing||composing||host.composing()||committing)return;if(event.key==='Enter'&&!(event.target instanceof HTMLButtonElement)){event.preventDefault();applyButton.click();}};
   afterComposition=refresh;
   refresh();queueMicrotask(()=>{if(ended||current()!==frame||picker)return;const focus=dialog.querySelector<HTMLInputElement>('#sheets-function-arg-'+(focusIndex??frame.draft.call.argumentIndex))??dialog.querySelector<HTMLInputElement>('.sheets-function-argument-controls input');focus?.focus();});
  }
  function renderLibrary(insertion:{source:string;start:number;end:number;parentArgument?:number}){
   stopPreview();dialog.classList.remove('sheets-arguments-dialog');dialog.replaceChildren();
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
   const insert=button('formulaArgumentsTitle','sheets-function-insert',()=>{
    const info=selectInfo();if(!info)return;
    const draft=createFunctionArgumentDraft(insertion.source,insertion.start,insertion.end,info.name,host.options());
    if(draft){frames.push({draft,...insertion.parentArgument===undefined?{}:{parentArgument:insertion.parentArgument}});renderArguments();}
   });
   if(frames.length)actions.append(button('formulaArgumentsBack','sheets-function-library-back',()=>renderArguments(insertion.parentArgument)));
   actions.append(insert,button('cancel','sheets-function-close',()=>finish(false)));
   const available=availableFormulaFunctions().filter(f=>allowed(f.name));let matches:readonly FormulaFunctionInfo[]=[];
   const selectInfo=()=>matches.find(f=>f.name===list.value);
   function show(){
    const info=selectInfo();insert.disabled=!info;details.replaceChildren();if(!info){details.append(element('p',t('formulaNoFunctions')));return;}
    details.append(element('h3',info.name),element('span',t(categoryKeys[info.category]),'sheets-function-category'),element('h4',t('formulaSyntax')),signature(info,formulaFunctionInputName(info.name,host.options())));
    let example=info.example;if(host.options().mode==='regional'){try{example=localizeFormula(example,host.options().locale);}catch{/* Keep a canonical example when a localized form is unavailable. */}}
    const sample=element('code',example);sample.dir='ltr';details.append(element('h4',t('formulaExample')),sample,element('p',t('formulaPartialSupport'),'sheets-function-scope-title'),element('p',t(scopeKey(info)),'muted'));
   }
   function filter(){const query=search.value.trim().toUpperCase(),selectedName=list.value;
    matches=available.filter(f=>(!category.value||f.category===category.value)&&(!query||f.name.includes(query)||formulaFunctionInputName(f.name,host.options()).includes(query)));
    list.replaceChildren();for(const info of matches){const option=element('option',formulaFunctionInputName(info.name,host.options()));option.value=info.name;list.append(option);}
    if(matches.some(f=>f.name===selectedName))list.value=selectedName;else if(matches[0])list.value=matches[0].name;
    count.textContent=t('formulaFunctionCount',{count:matches.length});show();
   }
   search.oninput=()=>{if(!composing)filter();};category.onchange=filter;list.onchange=show;list.ondblclick=()=>insert.click();
   dialog.onkeydown=event=>{event.stopPropagation();if(event.key==='Enter'&&!event.isComposing&&!composing&&!(event.target instanceof HTMLButtonElement)){event.preventDefault();insert.click();}};
   afterComposition=filter;
   dialog.append(title,fields,body,count);if(host.format==='xls')dialog.append(element('p',t('formulaLegacyScope'),'muted'));dialog.append(element('small',t('formulaReferenceHelp')),actions);filter();queueMicrotask(()=>search.isConnected&&search.focus());
  }
  dialog.oncancel=event=>{event.preventDefault();if(!composing&&!committing)finish(false);};
  dialog.addEventListener('compositionstart',()=>{composing=true;stopPreview();});
  dialog.addEventListener('compositionend',()=>{composing=false;afterComposition();});
  root.append(dialog);
  const existing=createFunctionArgumentDraft(source,start,end,undefined,host.options());
  if(existing&&allowed(existing.call.canonicalName)){frames.push({draft:existing});renderArguments();}else renderLibrary({source,start,end});
  dialog.showModal();
 }
 for(const input of inputs){
  input.setAttribute('role','combobox');input.setAttribute('aria-autocomplete','list');input.setAttribute('aria-haspopup','listbox');input.setAttribute('aria-controls',suggestions.id);input.setAttribute('aria-expanded','false');
  input.addEventListener('input',()=>{suppressed='';selected=0;update(input);});
  input.addEventListener('click',()=>update(input));input.addEventListener('focus',()=>update(input));input.addEventListener('select',()=>update(input));
  input.addEventListener('keyup',event=>{if(event instanceof KeyboardEvent&&!['Escape','Tab','Enter','ArrowUp','ArrowDown'].includes(event.key))update(input);});
  input.addEventListener('compositionstart',()=>hide());input.addEventListener('compositionend',()=>queueMicrotask(()=>update(input)));
  input.addEventListener('blur',event=>{if(event instanceof FocusEvent&&event.relatedTarget instanceof Node&&panel.contains(event.relatedTarget))return;hide();});
 }
 // A delayed grid scroll or scrolling the assistance list must not
 // dismiss a still-focused formula draft. Reposition without rebuilding
 // the options (which would reset the selection and scroll position).
 root.addEventListener('scroll',event=>{
  if(event.target instanceof Node&&panel.contains(event.target))return;
  if(panel.hidden)return;
  if(active?.isConnected&&document.activeElement===active&&!host.composing())position(active);
  else hide();
 },true);
 return{keydown,update,hide,openLibrary,dispose(){if(disposed)return;disposed=true;disposeLibrary?.();hide();active=undefined;panel.remove();}};
}
