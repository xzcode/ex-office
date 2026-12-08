// SPDX-License-Identifier: MIT
import {OfficeError} from '@office-ex/contracts';
import type {DocumentTextHit,TextSearchOptions,TextReplacePlan} from '@office-ex/core';
import {errorKey,type MessageKey} from '@office-ex/i18n';
export interface DocumentFindState {open:boolean;query:string;replacement:string;matchCase:boolean;selected?:string;searched:boolean;page:number;changed?:number}
interface FindHost{
 t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;
 number(n:number):string;
 find(options:TextSearchOptions):DocumentTextHit[];
 replace(options:TextSearchOptions,replacement:string,key?:string):TextReplacePlan;
 commit(plan:TextReplacePlan):boolean;
 navigate(hit:DocumentTextHit,focus:boolean):void;
 close():void;
 location(hit:DocumentTextHit):string;
 readOnly?:boolean;
}
export function documentFindDialog(host:FindHost,state:DocumentFindState):HTMLDialogElement{
 const t=host.t,el=<K extends keyof HTMLElementTagNameMap>(tag:K,text?:string):HTMLElementTagNameMap[K]=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;return n;};
 const dialog=el('dialog');dialog.id='document-find-dialog';dialog.className='sheet-find-dialog';
 const heading=el('h2',t('cellFindReplace'));heading.id='document-find-title';dialog.setAttribute('aria-labelledby',heading.id);
 const query=el('input');query.id='document-find-query';query.value=state.query;query.maxLength=256;query.autofocus=true;
 const replacement=el('input');replacement.id='document-find-replacement';replacement.value=state.replacement;replacement.maxLength=32767;replacement.disabled=!!host.readOnly;
 const flag=el('input');flag.type='checkbox';flag.id='document-find-case';flag.checked=state.matchCase;
 const label=(key:MessageKey,input:HTMLElement)=>{const l=el('label');l.append(el('span',t(key)),input);return l;};
 const fields=el('div');fields.className='sheet-find-fields';fields.append(label('cellFindWhat',query),label('cellReplaceWith',replacement));
 const flags=el('div');flags.className='sheet-find-options';flags.append(label('cellMatchCase',flag));
 const actions=el('div');actions.className='sheet-find-actions';const pages=el('div');pages.className='sheet-find-actions';
 const results=el('div');results.className='sheet-find-results';results.id='document-find-results';
 const status=el('p');status.id='document-find-status';status.setAttribute('role','status');
 const button=(key:MessageKey,id:string,action:()=>void)=>{const b=el('button',t(key));b.id=id;b.type='button';b.onclick=action;return b;};
 const options=()=>({query:state.query,matchCase:state.matchCase});
 const safe=(fn:()=>void)=>{try{fn();}catch(error){status.textContent=t(errorKey(error instanceof OfficeError?error.code:'internal'));}};
 let hits:DocumentTextHit[]=[];const size=100;
 const scan=()=>{
  hits=state.query?host.find(options()):[];state.searched=!!state.query;
  if(!hits.some(h=>h.key===state.selected))state.selected=undefined;
  state.page=Math.max(0,Math.min(state.page,Math.max(0,Math.ceil(hits.length/size)-1)));
 };
 function paint(){
  const selected=hits.find(h=>h.key===state.selected);
  next.disabled=all.disabled=!state.query;
  one.disabled=!!host.readOnly||!selected;many.disabled=!!host.readOnly||!hits.length;
  previous.disabled=state.page===0;following.disabled=(state.page+1)*size>=hits.length;
  results.replaceChildren();
  for(const [i,hit]of hits.slice(state.page*size,(state.page+1)*size).entries()){
   const b=el('button');b.type='button';b.className='document-find-hit sheet-find-hit';b.setAttribute('aria-pressed',String(hit.key===state.selected));
   const place=el('strong',host.location(hit));const text=el('span',hit.text);text.dir='auto';b.append(place,text);
   b.onclick=()=>choose(hit,state.page*size+i);results.append(b);
  }
  results.hidden=!state.searched||!hits.length;pages.hidden=hits.length<=size;
  status.textContent=state.changed!==undefined?t('documentFindChanged',{count:host.number(state.changed)})+(state.searched?' · '+t('documentFindMatches',{count:host.number(hits.length)}):''):state.searched?t('documentFindMatches',{count:host.number(hits.length)}):'';
 }
 function reset(){state.searched=false;state.selected=undefined;state.page=0;state.changed=undefined;hits=[];paint();}
 function choose(hit:DocumentTextHit,index:number){state.selected=hit.key;state.page=Math.floor(index/size);paint();host.navigate(hit,false);}
 const next=button('cellFindNext','document-find-next',()=>safe(()=>{scan();state.changed=undefined;if(!hits.length){paint();return;}const i=(hits.findIndex(h=>h.key===state.selected)+1)%hits.length;choose(hits[i]!,i);}));
 const all=button('cellFindAll','document-find-all',()=>safe(()=>{state.page=0;state.selected=undefined;state.changed=undefined;scan();paint();}));
 const replace=(all:boolean)=>safe(()=>{
  if(host.readOnly||!state.query||!all&&!state.selected)return;
  const plan=host.replace(options(),state.replacement,all?undefined:state.selected);
  state.changed=plan.changed;state.selected=undefined;
  if(plan.command){if(!host.commit(plan)){state.changed=undefined;paint();}return;}
  scan();paint();
 });
 const one=button('documentFindReplaceOne','document-find-replace',()=>replace(false));
 const many=button('cellReplaceAll','document-find-replace-all',()=>replace(true));
 const close=button('close','document-find-close',()=>{
  const hit=hits.find(h=>h.key===state.selected);state.open=false;dialog.close();host.close();if(hit)host.navigate(hit,true);
 });
 const previous=button('cellPrevPage','document-find-prev',()=>{state.page--;paint();});
 const following=button('cellNextPage','document-find-page-next',()=>{state.page++;paint();});
 pages.append(previous,following);actions.append(next,all,one,many,close);dialog.append(heading,fields,flags,actions,status,results,pages);
 query.oninput=()=>{state.query=query.value;reset();};replacement.oninput=()=>{state.replacement=replacement.value;state.changed=undefined;paint();};flag.onchange=()=>{state.matchCase=flag.checked;reset();};
 query.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();next.click();}};
 dialog.oncancel=e=>{e.preventDefault();close.click();};
 if(state.searched&&state.query)safe(scan);paint();return dialog;
}
export function documentFindShortcut(event:KeyboardEvent):boolean{
 if(event.isComposing)return false;
 const key=event.key.toLowerCase();
 return ((event.ctrlKey||event.metaKey)&&key==='f')||(event.ctrlKey&&key==='h')||(event.metaKey&&event.shiftKey&&key==='h');
}
