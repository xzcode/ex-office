// SPDX-License-Identifier: MIT
import {OfficeError} from '@office-ex/contracts';
import {findCells,replaceFoundCells,type CellSearchHit,type CellSearchOptions} from '@office-ex/sheets';
import {errorKey,type MessageKey} from '@office-ex/i18n';
import type {DocumentSnapshot,DocumentCommand} from '@office-ex/core';
import {cellLabel} from './sheets-geometry.js';

export interface SheetsFindState {
 open:boolean;query:string;replacement:string;scope:'sheet'|'workbook';sheetId:string;
 matchCase:boolean;wholeCell:boolean;searched:boolean;page:number;
 selected?:Pick<CellSearchHit,'sheetId'|'row'|'column'>;
 feedback?:{count:number;skipped:number};
 navigate?:Pick<CellSearchHit,'sheetId'|'row'|'column'>;
}
export interface SheetsFindHost {
 snapshot():DocumentSnapshot;execute(command:DocumentCommand):boolean;render():void;sheetId:string;
 navigate(hit:CellSearchHit):void;close():void;readOnly?:boolean;excludedRows?:ReadonlyMap<string,ReadonlySet<number>>;
 t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;
}
const same=(a:Pick<CellSearchHit,'sheetId'|'row'|'column'>,b?:Pick<CellSearchHit,'sheetId'|'row'|'column'>)=>!!b&&a.sheetId===b.sheetId&&a.row===b.row&&a.column===b.column;
export function sheetsFindDialog(host:SheetsFindHost,state:SheetsFindState):HTMLDialogElement {
 const t=host.t,dialog=document.createElement('dialog');dialog.id='sheet-find-dialog';dialog.className='sheet-find-dialog';
 const el=<K extends keyof HTMLElementTagNameMap>(tag:K,text?:string):HTMLElementTagNameMap[K]=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;return n;};
 const heading=el('h2',t('cellFindReplace'));heading.id='sheet-find-title';dialog.setAttribute('aria-labelledby',heading.id);
 const label=(key:MessageKey,input:HTMLElement)=>{const l=el('label');l.append(el('span',t(key)),input);return l;};
 const query=el('input');query.id='sheet-find-query';query.value=state.query;query.maxLength=256;query.autocomplete='off';query.autofocus=true;
 const replacement=el('input');replacement.id='sheet-find-replacement';replacement.value=state.replacement;replacement.maxLength=32767;replacement.disabled=!!host.readOnly;
 const scope=el('select');scope.id='sheet-find-scope';for(const [value,key] of [['sheet','cellScopeSheet'],['workbook','cellScopeBook']] as const){const o=el('option',t(key));o.value=value;scope.append(o);}scope.value=state.scope;
 const matchCase=el('input');matchCase.type='checkbox';matchCase.id='sheet-find-case';matchCase.checked=state.matchCase;
 const whole=el('input');whole.type='checkbox';whole.id='sheet-find-whole';whole.checked=state.wholeCell;
 const controls=el('div');controls.className='sheet-find-fields';controls.append(label('cellFindWhat',query),label('cellReplaceWith',replacement),label('cellSearchScope',scope));
 const options=el('div');options.className='sheet-find-options';options.append(label('cellMatchCase',matchCase),label('cellWholeMatch',whole));
 const help=el('p',t('cellSearchHelp'));help.className='muted';
 const status=el('p');status.id='sheet-find-status';status.setAttribute('role','status');
 const results=el('div');results.className='sheet-find-results';results.id='sheet-find-results';results.setAttribute('aria-label',t('cellFindAll'));
 const actions=el('div');actions.className='sheet-find-actions';
 const button=(key:MessageKey,id:string,fn:()=>void)=>{const b=el('button',t(key));b.id=id;b.type='button';b.onclick=fn;return b;};
 const searchOptions=():CellSearchOptions=>({query:state.query,matchCase:state.matchCase,wholeCell:state.wholeCell,excludedRows:host.excludedRows,...state.scope==='sheet'?{sheetId:state.sheetId}:{}});
 const safe=(fn:()=>void)=>{try{fn();}catch(e){status.textContent=t(errorKey(e instanceof OfficeError?e.code:'internal'));}};
 let hits:CellSearchHit[]=[];
 const pageSize=100;
 function reset(){state.searched=false;state.selected=undefined;state.feedback=undefined;state.page=0;hits=[];paint();}
 function scan(){
  if(!state.query){reset();return;}
  hits=findCells(host.snapshot(),searchOptions()).hits;state.searched=true;
  if(state.selected&&!hits.some(h=>same(h,state.selected)))state.selected=undefined;
  state.page=Math.max(0,Math.min(state.page,Math.max(0,Math.ceil(hits.length/pageSize)-1)));
 }
 function paint(){
  const canSearch=!!state.query;
  next.disabled=all.disabled=!canSearch;
  const selected=hits.find(h=>same(h,state.selected));
  one.disabled=!!host.readOnly||!selected?.replaceable;
  many.disabled=!!host.readOnly||!hits.some(h=>h.replaceable);
  previous.disabled=state.page===0;
  following.disabled=(state.page+1)*pageSize>=hits.length;
  results.replaceChildren();
  if(state.searched)for(const [index,hit]of hits.slice(state.page*pageSize,(state.page+1)*pageSize).entries()){
   const row=el('button');row.type='button';row.className='sheet-find-hit';row.setAttribute('aria-pressed',String(same(hit,state.selected)));
   const location=el('strong',hit.sheetName+'!'+cellLabel(hit.row,hit.column));location.dir='auto';
   const value=el('span',hit.text.slice(0,200)+(hit.text.length>200?'…':''));value.dir='auto';
   row.append(location,value);
   row.onclick=()=>selectHit(hit,state.page*pageSize+index);
   results.append(row);
  }
  const count=state.searched?t('cellMatches',{count:hits.length}):'';
  status.textContent=state.feedback?t('cellReplaced',state.feedback)+(count?' · '+count:''):count;
  results.hidden=!state.searched||!hits.length;
  pages.hidden=hits.length<=pageSize;
 }
 function selectHit(hit:CellSearchHit,index:number){
  state.selected={sheetId:hit.sheetId,row:hit.row,column:hit.column};
  state.page=Math.floor(index/pageSize);paint();host.navigate(hit);
  results.querySelector<HTMLElement>('[aria-pressed=true]')?.scrollIntoView({block:'nearest'});
 }
 const next=button('cellFindNext','sheet-find-next',()=>safe(()=>{
  scan();state.feedback=undefined;if(!hits.length){paint();return;}
  const previous=hits.findIndex(h=>same(h,state.selected)),index=(previous+1)%hits.length;
  selectHit(hits[index]!,index);
 }));
 const all=button('cellFindAll','sheet-find-all',()=>safe(()=>{state.page=0;state.selected=undefined;state.feedback=undefined;scan();paint();}));
 function replace(all:boolean){
  const selected=state.selected;if(!all&&!selected)return;
  const result=replaceFoundCells(host.snapshot(),searchOptions(),state.replacement,all?undefined:selected);
  if(result.command&&!host.execute(result.command)){status.textContent=t('errorInvalid');return;}
  state.feedback={count:result.changed,skipped:result.skipped};state.selected=undefined;state.searched=true;
  if(result.command)host.render();else{scan();paint();}
 }
 const one=button('cellReplaceCurrent','sheet-find-replace',()=>safe(()=>replace(false)));
 const many=button('cellReplaceAll','sheet-find-replace-all',()=>safe(()=>replace(true)));
 const close=button('close','sheet-find-close',()=>{state.open=false;dialog.close();host.close();});
 const pages=el('div');pages.className='sheet-find-actions';
 const previous=button('cellPrevPage','sheet-find-prev-page',()=>{state.page--;paint();});
 const following=button('cellNextPage','sheet-find-next-page',()=>{state.page++;paint();});
 pages.append(previous,following);
 actions.append(next,all,one,many,close);
 dialog.append(heading,controls,options,help,actions,status,results,pages);
 query.oninput=()=>{state.query=query.value;reset();};
 replacement.oninput=()=>{state.replacement=replacement.value;state.feedback=undefined;paint();};
 scope.onchange=()=>{state.scope=scope.value==='workbook'?'workbook':'sheet';if(state.scope==='sheet')state.sheetId=host.sheetId;reset();};
 matchCase.onchange=()=>{state.matchCase=matchCase.checked;reset();};
 whole.onchange=()=>{state.wholeCell=whole.checked;reset();};
 query.onkeydown=event=>{if(event.key==='Enter'&&!event.isComposing){event.preventDefault();next.click();}};
 dialog.oncancel=event=>{event.preventDefault();close.click();};
 if(state.searched&&state.query)safe(scan);
 paint();return dialog;
}
