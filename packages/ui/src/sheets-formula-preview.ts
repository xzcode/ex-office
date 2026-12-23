// SPDX-License-Identifier: MIT
import {createWorkerCalculationUpdate,parseFormula,serializeFormula,type WorkbookSnapshot} from '@office-ex/sheets';
import type {FormulaArgumentPreviewRequest,FormulaArgumentPreview} from './formula-assistance-ui.js';
interface PreviewContext {document:WorkbookSnapshot;revision:number;sheetId:string;row:number;column:number;mode:'canonical'|'regional';locale:string;maxRows:number;maxColumns:number}
/** At most one running preview and one replacement are retained while typing. */
export function createFormulaPreview(context:PreviewContext){
 type Task={id:number;request:FormulaArgumentPreviewRequest;resolve:(answer:FormulaArgumentPreview)=>void};
 let worker:Worker|undefined,active:Task|undefined,queued:Task|undefined,timer:ReturnType<typeof setTimeout>|undefined,sequence=0,closed=false,sent=false;
 const unavailable=(request:FormulaArgumentPreviewRequest):FormulaArgumentPreview=>({formula:{state:'unsupported',text:''},function:{state:'unsupported',text:''},arguments:request.arguments.map(source=>({state:source.trim()?'unsupported':'empty',text:''}))});
 const canonical=(source:string)=>{if(!source.trim())return '';try{return serializeFormula(parseFormula(source.startsWith('=')?source:'='+source,{mode:context.mode,locale:context.locale}));}catch{return source.startsWith('=')?source:'='+source;}};
 const stop=()=>{clearTimeout(timer);worker?.terminate();worker=undefined;sent=false;};
 function dispatch(){
  if(closed||active||!queued)return;active=queued;queued=undefined;const task=active;
  try{
   if(!worker){worker=new Worker(new URL('./sheets-formula-preview-worker.js',import.meta.url),{type:'module'});worker.onmessage=event=>{if(!active||event.data.id!==active.id)return;clearTimeout(timer);const done=active;active=undefined;done.resolve(event.data.preview);dispatch();};worker.onerror=()=>{const failed=active;active=undefined;stop();if(failed)failed.resolve(unavailable(failed.request));dispatch();};}
   const update=sent?undefined:createWorkerCalculationUpdate(undefined,context.document,context.revision);sent=true;
   const transfer:Transferable[]=update?.kind==='packed-full'?update.sheets.map(s=>s.numbers.buffer):[];
   const {request}=task;worker.postMessage({...context,document:undefined,id:task.id,update,source:canonical(request.source),functionSource:canonical(request.functionSource),arguments:request.arguments.map(canonical)},transfer);
   timer=setTimeout(()=>{if(active?.id!==task.id)return;active=undefined;stop();task.resolve(unavailable(task.request));dispatch();},3000);
  }catch{active=undefined;stop();task.resolve(unavailable(task.request));dispatch();}
 }
 return {
  preview(request:FormulaArgumentPreviewRequest):Promise<FormulaArgumentPreview>{return new Promise(resolve=>{if(closed){resolve(unavailable(request));return;}if(queued)queued.resolve(unavailable(queued.request));queued={id:++sequence,request,resolve};dispatch();});},
  close():void{if(closed)return;closed=true;stop();if(active)active.resolve(unavailable(active.request));if(queued)queued.resolve(unavailable(queued.request));active=queued=undefined;}
 };
}
