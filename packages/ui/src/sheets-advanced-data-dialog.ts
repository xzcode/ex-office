// SPDX-License-Identifier: MIT
import {OfficeError} from '@office-ex/contracts';
import type {DocumentSnapshot,DocumentCommand} from '@office-ex/core';
import type {MessageKey} from '@office-ex/i18n';
import {splitTextColumns,removeDuplicateRows,cleanDataText,consolidateData,flashFillData,goalSeek,simulateData,assertCellRange,type CellRange,type DataArea,type DataCell,type DataPlan,type CleanMode,type ConsolidateAggregate} from '@office-ex/sheets';
import {cellLabel,columnLabel} from './sheets-geometry.js';
export type AdvancedDataMode='split'|'duplicates'|'clean'|'consolidate'|'flash'|'goal'|'simulate';
export const advancedDataKeys={split:'sheetAdvancedSplit',duplicates:'sheetAdvancedDuplicates',clean:'sheetAdvancedClean',consolidate:'sheetAdvancedConsolidate',flash:'sheetAdvancedFlash',goal:'sheetAdvancedGoal',simulate:'sheetAdvancedSimulate'} as const;
interface Host{
 snapshot():DocumentSnapshot;
 current():boolean;
 t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;
 apply(command:DocumentCommand):boolean;
 checkSource(area:DataArea):void;
}
function col(value:string):number{
 if(!/^[A-Za-z]{1,3}$/.test(value))throw new OfficeError('invalid','Invalid column');
 return [...value.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
}
function cell(value:string,sheetId:string):DataCell{
 const m=/^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(value.trim());
 if(!m)throw new OfficeError('invalid','Invalid cell address');
 const row=Number(m[2]),column=col(m[1]!);assertCellRange({row,column,rowCount:1,columnCount:1});return {sheetId,row,column};
}
function area(value:string,sheetId:string):DataArea{
 const parts=value.trim().split(':');if(parts.length<1||parts.length>2)throw new OfficeError('invalid','Invalid data range');
 const a=cell(parts[0]!,sheetId),b=cell(parts[1]??parts[0]!,sheetId),range={row:a.row,column:a.column,rowCount:b.row-a.row+1,columnCount:b.column-a.column+1};
 assertCellRange(range,100000);return {sheetId,range};
}
const rangeText=(r:CellRange)=>cellLabel(r.row,r.column)+':'+cellLabel(r.row+r.rowCount-1,r.column+r.columnCount-1);
const scalar=(s:string):number=>{
 const v=s.trim();if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(v)||!Number.isFinite(Number(v)))throw new OfficeError('invalid','Enter a finite number');
 return Number(v);
};
const list=(s:string)=>s.split(',').map(scalar);
export function advancedDataDialog(host:Host,sheetId:string,selection:CellRange,mode:AdvancedDataMode):HTMLDialogElement{
 const before=host.snapshot();if(before.document.kind!=='sheets')throw new OfficeError('invalid','Expected workbook');const doc=before.document,t=host.t;
 const el=<K extends keyof HTMLElementTagNameMap>(tag:K,value=''):HTMLElementTagNameMap[K]=>{const n=document.createElement(tag);n.textContent=value;return n;};
 const dialog=el('dialog');dialog.id='sheet-advanced-data-dialog';dialog.className='sheet-validation-dialog sheet-advanced-data-dialog';
 const heading=el('h2',t(advancedDataKeys[mode]));heading.id='sheet-advanced-title';dialog.setAttribute('aria-labelledby',heading.id);
 const status=el('p');status.id='sheet-advanced-status';status.setAttribute('role','status');
 const result=el('div');result.id='sheet-advanced-preview';result.className='sheet-advanced-preview';
 const body=el('div');body.className='sheet-advanced-fields';
 const button=(key:MessageKey,id:string,action:()=>void)=>{const b=el('button',t(key));b.id='sheet-advanced-'+id;b.type='button';b.onclick=()=>{try{action();}catch(e){status.textContent=e instanceof Error?e.message:String(e);}};return b;};
 let plan:DataPlan|undefined,apply:HTMLButtonElement|undefined;
 const invalidate=()=>{plan=undefined;if(apply)apply.disabled=true;result.replaceChildren();status.textContent='';};
 const input=(id:string,value='',max=256)=>{const n=el('input');n.id='sheet-advanced-'+id;n.value=value;n.maxLength=max;n.spellcheck=false;n.oninput=invalidate;return n;};
 const checkbox=(id:string,checked=false)=>{const n=el('input');n.id='sheet-advanced-'+id;n.type='checkbox';n.checked=checked;n.onchange=invalidate;return n;};
 const select=(id:string,options:readonly [string,string][],value?:string)=>{const n=el('select');n.id='sheet-advanced-'+id;for(const [v,title]of options){const o=el('option',title);o.value=v;n.append(o);}if(value!==undefined)n.value=value;n.onchange=invalidate;return n;};
 const label=(key:MessageKey,n:HTMLElement,parent:HTMLElement=body)=>{const l=el('label');l.append(el('span',t(key)),n);n.setAttribute('aria-label',t(key));parent.append(l);return l;};
 const worksheets=doc.sheets.map(s=>[s.id,s.name] as [string,string]);
 const source=input('source',rangeText(selection)),destination=input('destination',cellLabel(selection.row,Math.min(16384,selection.column+selection.columnCount+1)));
 const destSheet=select('destination-sheet',worksheets,sheetId),overwrite=checkbox('overwrite');
 const sourceArea=()=>{const src=area(source.value,sheetId);host.checkSource(src);return src;};
 const dest=()=>cell(destination.value,destSheet.value);
 let calculate:()=>DataPlan;
 const help=el('p',t('sheetAdvancedPreviewNote'));help.className='muted';
 const addDest=()=>{label('sheetPivotDestination',destSheet);label('sheetAddress',destination);label('sheetAdvancedOverwrite',overwrite);};
 if(mode==='split'){
  label('sheetAddress',source);destination.value=cellLabel(selection.row,selection.column);addDest();
  const method=select('split-method',[['delimiter',t('sheetAdvancedDelimiter')],['fixed',t('sheetAdvancedFixed')]]),separator=select('delimiter',[[',',','],[';',';'],['|','|'],['tab','Tab'],['space',t('sheetAdvancedSpace')],['custom',t('sheetAdvancedCustom')]]),custom=input('custom-delimiter',':',1),quoted=checkbox('quoted',true),cuts=input('cuts','3,6');
  label('sheetAdvancedMethod',method);const sepLabel=label('sheetAdvancedDelimiter',separator),customLabel=label('sheetAdvancedCustom',custom),quoteLabel=label('sheetAdvancedQuoted',quoted),cutLabel=label('sheetAdvancedCuts',cuts);
  const refresh=()=>{sepLabel.hidden=quoteLabel.hidden=method.value==='fixed';customLabel.hidden=method.value==='fixed'||separator.value!=='custom';cutLabel.hidden=method.value!=='fixed';invalidate();};
  method.onchange=separator.onchange=refresh;refresh();
  calculate=()=>splitTextColumns(before,sourceArea(),dest(),method.value==='fixed'?{kind:'fixed',cuts:list(cuts.value)}:{kind:'delimiter',delimiter:separator.value==='tab'?'\t':separator.value==='space'?' ':separator.value==='custom'?custom.value:separator.value,quoted:quoted.checked},overwrite.checked);
 }else if(mode==='duplicates'){
  label('sheetAddress',source);const keys=input('keys',Array.from({length:Math.min(16,selection.columnCount)},(_,i)=>columnLabel(selection.column+i)).join(','),1024),header=checkbox('header',true),matchCase=checkbox('case');label('sheetAdvancedKeys',keys);label('dataHeaders',header);label('cellMatchCase',matchCase);
  calculate=()=>removeDuplicateRows(before,sourceArea(),keys.value.split(',').map(v=>col(v.trim())),header.checked,matchCase.checked);
 }else if(mode==='clean'){
  label('sheetAddress',source);const method=select('clean-method',[['trim',t('sheetAdvancedTrim')],['clean',t('sheetAdvancedControls')],['trimClean',t('sheetAdvancedTrimClean')],['upper',t('sheetAdvancedUpper')],['lower',t('sheetAdvancedLower')]]);label('sheetAdvancedMethod',method);
  calculate=()=>cleanDataText(before,sourceArea(),method.value as CleanMode);
 }else if(mode==='flash'){
  label('sheetAddress',source);const target=input('target-column',columnLabel(Math.min(16384,selection.column+selection.columnCount)),3);label('sheetAdvancedExamples',target);
  body.append(el('p',t('sheetAdvancedExampleNote')));calculate=()=>{const a=sourceArea(),c=col(target.value.trim());host.checkSource({sheetId,range:{...a.range,column:c,columnCount:1}});return flashFillData(before,a,c);};
 }else if(mode==='consolidate'){
  const sourceRows=el('div');sourceRows.id='sheet-advanced-sources';body.append(sourceRows);
  const inputs:{sheet:HTMLSelectElement;range:HTMLInputElement;row:HTMLElement}[]=[];
  function add(initialSheet:string){
   if(inputs.length>=8)return;
   const i=inputs.length,section=el('fieldset'),sh=select('source-sheet-'+i,worksheets,initialSheet),range=input('source-range-'+i,rangeText(selection));
   section.append(el('legend',String(i+1)));label('sheetPivotSource',sh,section);label('sheetAddress',range,section);sourceRows.append(section);inputs.push({sheet:sh,range,row:section});invalidate();
  }
  add(sheetId);add(doc.sheets.find(s=>s.id!==sheetId)?.id??sheetId);
  const actions=el('div');actions.className='sheet-audit-actions';actions.append(button('dataAddLevel','source-add',()=>add(sheetId)),button('dataRemoveLevel','source-remove',()=>{if(inputs.length>2){inputs.pop()!.row.remove();invalidate();}}));body.append(actions);
  const aggregate=select('aggregate',[['sum',t('sheetPivotSum')],['count',t('sheetPivotCount')],['average',t('sheetPivotAverage')],['min',t('sheetConditionalMin')],['max',t('sheetConditionalMax')]]),headerRow=checkbox('header-row'),headerColumn=checkbox('header-column');
  label('sheetPivotAggregate',aggregate);label('sheetAdvancedHeaderRow',headerRow);label('sheetAdvancedHeaderColumn',headerColumn);addDest();
  calculate=()=>consolidateData(before,inputs.map(i=>{const a=area(i.range.value,i.sheet.value);host.checkSource(a);return a;}),dest(),aggregate.value as ConsolidateAggregate,headerRow.checked,headerColumn.checked,overwrite.checked);
 }else{
  const formulaSheet=select('formula-sheet',worksheets,sheetId),formula=input('formula',cellLabel(selection.row,selection.column)),firstSheet=select('input-sheet',worksheets,sheetId),first=input('input',cellLabel(selection.row,Math.max(1,selection.column-1)));
  label('sheetPivotSource',formulaSheet);label('sheetAdvancedFormula',formula);label('sheetPivotSource',firstSheet);label('sheetAdvancedChanging',first);
  const ref=(sh:HTMLSelectElement,addr:HTMLInputElement)=>{const c=cell(addr.value,sh.value);host.checkSource({sheetId:c.sheetId,range:{row:c.row,column:c.column,rowCount:1,columnCount:1}});return c;};
  const clock=()=>performance.now();
  if(mode==='goal'){
   const target=input('wanted','100'),lower=input('lower','0'),upper=input('upper','100');label('sheetAdvancedTarget',target);label('sheetConditionalMin',lower);label('sheetConditionalMax',upper);
   calculate=()=>goalSeek(before,ref(formulaSheet,formula),ref(firstSheet,first),scalar(target.value),scalar(lower.value),scalar(upper.value),{now:clock});
  }else{
   const scenarios=input('values','1,2,3,4,5',1024),two=checkbox('two-inputs'),secondSheet=select('second-sheet',worksheets,sheetId),second=input('second','B1'),secondValues=input('second-values','10,20,30',1024);
   label('sheetAdvancedScenarios',scenarios);label('sheetAdvancedTwoInputs',two);
   const group=el('fieldset');group.append(el('legend',t('sheetAdvancedSecondInput')));label('sheetPivotSource',secondSheet,group);label('sheetAdvancedChanging',second,group);label('sheetAdvancedScenarios',secondValues,group);group.hidden=true;body.append(group);
   two.onchange=()=>{group.hidden=!two.checked;invalidate();};addDest();body.append(el('p',t('sheetAdvancedStaticNote')));
   calculate=()=>simulateData(before,ref(formulaSheet,formula),[{cell:ref(firstSheet,first),values:list(scenarios.value)},...two.checked?[{cell:ref(secondSheet,second),values:list(secondValues.value)}]:[]],dest(),overwrite.checked,{now:clock});
  }
 }
 const verify=()=>{if(!host.current()||host.snapshot().revision!==before.revision)throw new OfficeError('conflict','Workbook changed; reopen the data tool');};
 const preview=button('sheetAdvancedPreview','preview-button',()=>{
  verify();invalidate();const computed=calculate();plan=computed;
  const table=el('table');const tbody=el('tbody');for(const row of computed.rows){const tr=el('tr');for(const text of row)tr.append(el('td',text));tbody.append(tr);}table.append(tbody);result.append(table);
  status.textContent=t('sheetAdvancedAffected',{count:computed.affected})+(mode==='duplicates'?' · '+t('sheetAdvancedRemoved',{count:computed.detail??0}):'');if(apply)apply.disabled=false;
 });
 apply=button('dataApply','apply',()=>{verify();if(!plan)throw new OfficeError('invalid','Preview the operation first');if(host.apply(plan.command))dialog.close();});apply.disabled=true;
 const actions=el('div');actions.className='sheet-audit-actions';actions.append(button('cancel','close',()=>dialog.close()),preview,apply);
 dialog.append(heading,help,body,status,result,actions);dialog.addEventListener('close',()=>dialog.remove(),{once:true});
 return dialog;
}
