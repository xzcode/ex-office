// SPDX-License-Identifier: MIT
import {OfficeError} from '@office-ex/contracts';
import {errorKey,type MessageKey} from '@office-ex/i18n';
import type {CellRange,DataFilter,FilterCriterion,FilterOperator,SortKey} from '@office-ex/sheets';
import {cellLabel,columnLabel} from './sheets-geometry.js';

export interface SheetsDataState {kind:'sort'|'filter';sheetId:string;range:CellRange;column:number}
interface DataHost {
 t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;
 existing?:DataFilter;nativeFilter?:boolean;
 sort(keys:SortKey[],header:boolean,matchCase:boolean):boolean;
 filter(criteria:FilterCriterion[]):boolean;
 close():void;
}
interface Level {column:string;direction:string;value:string}
const operators:readonly [FilterOperator,MessageKey][]=[['equal','dataEqual'],['contains','dataContains'],['greater','dataGreater'],['less','dataLess'],['blank','dataBlank'],['notBlank','dataNotBlank']];
export function sheetsDataDialog(host:DataHost,state:SheetsDataState):HTMLDialogElement {
 const t=host.t,sorting=state.kind==='sort',range=state.range;
 const el=<K extends keyof HTMLElementTagNameMap>(tag:K,text?:string):HTMLElementTagNameMap[K]=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;return n;};
 const dialog=el('dialog');dialog.id='sheet-data-dialog';dialog.className='sheet-find-dialog';
 const heading=el('h2',t(sorting?'dataSort':'dataFilter'));heading.id='sheet-data-title';dialog.setAttribute('aria-labelledby',heading.id);
 const name=cellLabel(range.row,range.column)+':'+cellLabel(range.row+range.rowCount-1,range.column+range.columnCount-1);
 const address=el('p',t('sheetAddress')+': '+name);address.id='sheet-data-range';
 const levelPanel=el('div');levelPanel.id='sheet-data-levels';
 const flags=el('div');flags.className='sheet-find-options';
 const header=el('input');header.type='checkbox';header.checked=true;header.id='sheet-sort-header';
 const matchCase=el('input');matchCase.type='checkbox';matchCase.id='sheet-sort-case';
 const label=(text:MessageKey,input:HTMLElement)=>{const n=el('label');n.append(input,el('span',t(text)));return n;};
 if(sorting)flags.append(label('dataHeaders',header),label('cellMatchCase',matchCase));
 const help=el('p',sorting?'':t(host.nativeFilter?'dataNativeFilterHelp':'dataFilterHelp'));help.className='muted';help.hidden=sorting;
 const status=el('p');status.setAttribute('role','status');status.id='sheet-data-status';
 const initial=columnLabel(Math.min(range.column+range.columnCount-1,Math.max(range.column,state.column)));
 const levels:Level[]=!sorting&&host.existing?host.existing.criteria.map(c=>({column:columnLabel(c.column),direction:c.operator,value:c.value})):[{column:initial,direction:sorting?'asc':'equal',value:''}];
 const button=(key:MessageKey,id:string,action:()=>void)=>{const b=el('button',t(key));b.id=id;b.type='button';b.onclick=action;return b;};
 const add=button('dataAddLevel','sheet-data-add-level',()=>{
  const used=new Set(levels.map(l=>l.column.trim().toUpperCase()));
  let c=range.column;while(c<range.column+range.columnCount&&used.has(columnLabel(c)))c++;
  if(c>=range.column+range.columnCount)return;
  levels.push({column:columnLabel(c),direction:sorting?'asc':'equal',value:''});paint();
 });
 function paint(){
  levelPanel.replaceChildren();
  for(const [i,level]of levels.entries()){
   const row=el('div');row.className='sheet-data-level';
   const col=el('input');col.id='sheet-data-column-'+i;col.type='text';col.maxLength=3;col.value=level.column;col.placeholder='A';col.setAttribute('aria-label',t('dataColumn'));col.oninput=()=>{level.column=col.value;};
   if(range.columnCount<=128){
    const list=el('datalist');list.id='sheet-data-columns-'+i;
    for(let c=range.column;c<range.column+range.columnCount;c++){const opt=el('option');opt.value=columnLabel(c);list.append(opt);}
    col.setAttribute('list',list.id);row.append(list);
   }
   const direction=el('select');direction.id='sheet-data-operator-'+i;direction.setAttribute('aria-label',t(sorting?'dataSort':'dataFilter'));
   const options:readonly [string,MessageKey][]=sorting?[['asc','dataAscending'],['desc','dataDescending']]:operators;
   for(const [value,key]of options){const opt=el('option',t(key));opt.value=value;direction.append(opt);}
   direction.value=level.direction;
   const value=el('input');value.id='sheet-data-value-'+i;value.value=level.value;value.maxLength=32767;value.setAttribute('aria-label',t('cellFindWhat'));value.oninput=()=>{level.value=value.value;};
   const hideValue=()=>{value.hidden=sorting||level.direction==='blank'||level.direction==='notBlank';};
   direction.onchange=()=>{level.direction=direction.value;hideValue();};hideValue();
   const remove=button('dataRemoveLevel','sheet-data-remove-'+i,()=>{levels.splice(i,1);paint();});remove.disabled=levels.length===1;
   row.append(col,direction,value,remove);levelPanel.append(row);
  }
  add.disabled=levels.length>=Math.min(8,range.columnCount);
 }
 const column=(value:string)=>{const s=value.trim().toUpperCase();if(!/^[A-Z]{1,3}$/.test(s))throw new OfficeError('invalid','Invalid column');let n=0;for(const c of s)n=n*26+c.charCodeAt(0)-64;return n;};
 const apply=button('dataApply','sheet-data-apply',()=>{
  try{
   if(sorting){if(!host.sort(levels.map(l=>({column:column(l.column),descending:l.direction==='desc'})),header.checked,matchCase.checked))return;}
   else if(!host.filter(levels.map(l=>({column:column(l.column),operator:l.direction as FilterOperator,value:l.value}))))return;
   dialog.close();host.close();
  }catch(error){status.textContent=t(errorKey(error instanceof OfficeError?error.code:'internal'))+(error instanceof Error?' · '+error.message:'');}
 });
 const close=button('close','sheet-data-close',()=>{dialog.close();host.close();});
 dialog.oncancel=e=>{e.preventDefault();close.click();};
 const actions=el('div');actions.className='sheet-find-actions';actions.append(add,apply,close);
 dialog.append(heading,address,flags,levelPanel,help,status,actions);paint();return dialog;
}
