// SPDX-License-Identifier: MIT
import {OfficeError} from '@office-ex/contracts';
import type {DocumentSnapshot,DocumentCommand,SheetPrintSettings,DeepReadonly} from '@office-ex/core';
import type {MessageKey} from '@office-ex/i18n';
import {changeSheetPrintSettings,layoutSheetsPrint,DEFAULT_PRINT_MARGINS,assertCellRange,type CellRange,type SheetPrintLayout} from '@office-ex/sheets';
import {previewModelPatch} from '@office-ex/core';
import {cellLabel,columnLabel} from './sheets-geometry.js';
import {renderSheetPrintPage} from './sheets-print-page.js';
interface Host {snapshot():DocumentSnapshot;current():boolean;t(key:MessageKey,args?:Readonly<Record<string,string|number>>):string;apply(command:DocumentCommand):boolean}
const mm=36000;
const col=(s:string)=>[...s.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
function range(v:string):CellRange{
 const m=/^\$?([A-Za-z]{1,3})\$?([1-9]\d*)(?::\$?([A-Za-z]{1,3})\$?([1-9]\d*))?$/.exec(v.trim());if(!m)throw new OfficeError('invalid','Invalid print area');
 const row=Number(m[2]),column=col(m[1]!),last=Number(m[4]??m[2]),right=col(m[3]??m[1]!);
 const r={row,column,rowCount:last-row+1,columnCount:right-column+1};assertCellRange(r);return r;
}
const formatRange=(r:DeepReadonly<CellRange>)=>cellLabel(r.row,r.column)+':'+cellLabel(r.row+r.rowCount-1,r.column+r.columnCount-1);
export function sheetsPrintDialog(host:Host,sheetId:string,selection:CellRange):HTMLDialogElement{
 const before=host.snapshot();if(before.document.kind!=='sheets')throw new OfficeError('invalid','Expected workbook');const book=before.document,sheet=book.sheets.find(s=>s.id===sheetId)!;const old=sheet.print??{},t=host.t;
 const el=<K extends keyof HTMLElementTagNameMap>(tag:K,text=''):HTMLElementTagNameMap[K]=>{const n=document.createElement(tag);n.textContent=text;return n;};
 const dialog=el('dialog');dialog.id='sheet-print-dialog';dialog.className='sheet-validation-dialog sheet-print-dialog';
 const heading=el('h2',t('sheetPrintSetup'));heading.id='sheet-print-title';dialog.setAttribute('aria-labelledby',heading.id);
 const fields=el('div'),status=el('p');status.id='sheet-print-status';status.setAttribute('role','status');
 const preview=el('div');preview.id='sheet-print-preview';preview.className='sheet-print-preview';
 let layout:SheetPrintLayout|undefined,index=0;
 const invalidate=()=>{layout=undefined;preview.replaceChildren();status.textContent='';};
 const input=(id:string,value:string)=>{const n=el('input');n.id='sheet-print-'+id;n.value=value;n.maxLength=1024;n.oninput=invalidate;return n;};
 const check=(id:string,value:boolean)=>{const n=el('input');n.id='sheet-print-'+id;n.type='checkbox';n.checked=value;n.onchange=invalidate;return n;};
 const select=(id:string,options:readonly [string,string][],value:string)=>{const n=el('select');n.id='sheet-print-'+id;for(const [key,title]of options){const o=el('option',title);o.value=key;n.append(o);}n.value=value;n.onchange=invalidate;return n;};
 const label=(key:MessageKey,n:HTMLElement,container=fields)=>{const l=el('label');l.append(el('span',t(key)),n);container.append(l);return l;};
 const button=(key:MessageKey,id:string,action:()=>void)=>{const b=el('button',t(key));b.id='sheet-print-'+id;b.type='button';b.onclick=()=>{try{action();}catch(e){status.textContent=e instanceof Error?e.message:String(e);}};return b;};
 const paper=select('paper',[['a4','A4'],['a3','A3'],['letter','Letter'],['legal','Legal']],old.paper??'a4'),orientation=select('orientation',[['portrait',t('sheetPrintPortrait')],['landscape',t('sheetPrintLandscape')]],old.orientation??'portrait');
 label('sheetPrintPaper',paper);label('sheetPrintOrientation',orientation);
 const printArea=input('area',old.area?formatRange(old.area):'');label('sheetPrintArea',printArea);fields.append(button('sheetPrintUseSelection','selection',()=>{printArea.value=formatRange(selection);invalidate();}));
 const rows=input('rows',old.repeatRows?old.repeatRows.first+':'+old.repeatRows.last:''),columns=input('columns',old.repeatColumns?columnLabel(old.repeatColumns.first)+':'+columnLabel(old.repeatColumns.last):'');
 label('sheetPrintRepeatRows',rows);label('sheetPrintRepeatColumns',columns);
 const mode=select('mode',[['scale',t('sheetPrintScale')],['fit',t('sheetPrintFit')]],old.fit?'fit':'scale'),scale=input('scale',String(old.scale??100)),fitWidth=input('fit-width',String(old.fit?.width??1)),fitHeight=input('fit-height',String(old.fit?.height??0));
 label('sheetPrintScale',mode);const sc=label('sheetPrintScalePercent',scale),fw=label('sheetPrintFitWidth',fitWidth),fh=label('sheetPrintFitHeight',fitHeight);
 const rowBreak=input('row-breaks',(old.rowBreaks??[]).join(',')),colBreak=input('col-breaks',(old.columnBreaks??[]).map(columnLabel).join(','));
 const rb=label('sheetPrintRowBreaks',rowBreak),cb=label('sheetPrintColBreaks',colBreak);
 const refresh=()=>{sc.hidden=rb.hidden=cb.hidden=mode.value==='fit';fw.hidden=fh.hidden=mode.value!=='fit';invalidate();};mode.onchange=refresh;
 const marginKeys={left:'sheetPrintLeft',right:'sheetPrintRight',top:'sheetPrintTop',bottom:'sheetPrintBottom',header:'sheetPrintHeaderMargin',footer:'sheetPrintFooterMargin'} as const;
 const margins=Object.fromEntries(Object.entries(marginKeys).map(([key,title])=>{const n=input('margin-'+key,String(Number(((old.margins??DEFAULT_PRINT_MARGINS)[key as keyof typeof DEFAULT_PRINT_MARGINS]/mm).toFixed(4))));label(title,n);return [key,n];})) as Record<keyof typeof DEFAULT_PRINT_MARGINS,HTMLInputElement>;
 const header=input('header',old.header??''),footer=input('footer',old.footer??'');header.maxLength=footer.maxLength=255;label('sheetPrintHeader',header);label('sheetPrintFooter',footer);
 const grid=check('grid',!!old.gridLines),headings=check('headings',!!old.headings),hc=check('hcenter',!!old.horizontalCentered),vc=check('vcenter',!!old.verticalCentered);
 label('sheetPrintGrid',grid);label('sheetPrintHeadings',headings);label('sheetPrintHCenter',hc);label('sheetPrintVCenter',vc);
 const order=select('order',[['downThenOver',t('sheetPrintDownFirst')],['overThenDown',t('sheetPrintAcrossFirst')]],old.order??'downThenOver');label('sheetPrintOrder',order);
 const number=(v:string)=>{if(!/^\d+(?:\.\d+)?$/.test(v.trim())||!Number.isFinite(Number(v)))throw new OfficeError('invalid','Invalid print number');return Number(v);};
 const repeat=(v:string,isRow:boolean)=>{if(!v.trim())return undefined;const m=(isRow?/^(\d+):(\d+)$/:/^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/).exec(v.trim());if(!m)throw new OfficeError('invalid','Invalid repeat range');return {first:isRow?Number(m[1]):col(m[1]!),last:isRow?Number(m[2]):col(m[2]!)};};
 const breaks=(v:string,row:boolean)=>v.trim()?v.split(',').map(x=>{const s=x.trim();if(row)return number(s);if(!/^[A-Za-z]{1,3}$/.test(s))throw new OfficeError('invalid','Invalid column break');return col(s);}).sort((a,b)=>a-b):undefined;
 function settings():SheetPrintSettings{
  const rr=repeat(rows.value,true),cc=repeat(columns.value,false),r=breaks(rowBreak.value,true),c=breaks(colBreak.value,false);
  return {paper:paper.value as SheetPrintSettings['paper'],orientation:orientation.value as SheetPrintSettings['orientation'],margins:Object.fromEntries(Object.entries(margins).map(([k,n])=>[k,Math.round(number(n.value)*mm)])) as SheetPrintSettings['margins'],
   ...printArea.value.trim()?{area:range(printArea.value)}:{},...rr?{repeatRows:rr}:{},...cc?{repeatColumns:cc}:{},
   ...mode.value==='fit'?{fit:{width:number(fitWidth.value),height:number(fitHeight.value)}}:{scale:number(scale.value),...r?{rowBreaks:r}:{},...c?{columnBreaks:c}:{}},
   ...header.value?{header:header.value}:{},...footer.value?{footer:footer.value}:{},...grid.checked?{gridLines:true}:{},...headings.checked?{headings:true}:{},...hc.checked?{horizontalCentered:true}:{},...vc.checked?{verticalCentered:true}:{},...order.value==='overThenDown'?{order:'overThenDown'}:{}};
 }
 function verify(){if(!host.current()||host.snapshot().revision!==before.revision)throw new OfficeError('conflict','Workbook changed; reopen print settings');}
 function show(){
  if(!layout)return;const p=layout.pages[index]!;preview.replaceChildren();
  const scale=Math.min(1,480/(p.width/9525),520/(p.height/9525)),frame=el('div'),page=el('div');Object.assign(frame.style,{width:p.width/9525*scale+'px',height:p.height/9525*scale+'px',margin:'auto',position:'relative',overflow:'hidden',boxShadow:'0 0 3px #94a3b8'});page.style.transformOrigin='top left';page.style.transform='scale('+scale+')';frame.append(page);preview.append(frame);
  renderSheetPrintPage(page,p,book.defaultTextStyle);status.textContent=t('sheetPrintPageCount',{page:index+1,total:layout.pages.length})+' · '+p.sheetName+' · '+Math.round(p.scale*100)+'%';
 }
 const actions=el('div');actions.className='sheet-audit-actions';
 actions.append(button('sheetPrintPreview','preview-button',()=>{verify();const cmd=changeSheetPrintSettings(before,sheetId,settings());layout=layoutSheetsPrint(previewModelPatch(before,cmd),{now:()=>performance.now(),deadline:performance.now()+8000});index=Math.max(0,layout.pages.findIndex(p=>p.sheetId===sheetId));show();}),button('sheetPrintPrevious','previous',()=>{if(layout&&index>0){index--;show();}}),button('sheetPrintNext','next',()=>{if(layout&&index+1<layout.pages.length){index++;show();}}),button('sheetPrintReset','reset',()=>{verify();if(old&&sheet.print&&host.apply(changeSheetPrintSettings(before,sheetId,undefined)))dialog.close();}),button('cancel','close',()=>dialog.close()),button('dataApply','apply',()=>{verify();if(host.apply(changeSheetPrintSettings(before,sheetId,settings())))dialog.close();}));
 dialog.append(heading,el('p',t('sheetPrintHelp')),fields,status,preview,actions);dialog.addEventListener('close',()=>dialog.remove(),{once:true});refresh();return dialog;
}
