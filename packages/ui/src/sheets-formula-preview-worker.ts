// SPDX-License-Identifier: MIT
/** Isolated, cancellable function-argument previews. The document is immutable. */
import {WorkbookCalculator,applyCalculationUpdate,unpackWorkerCalculationUpdate,type CalculationVersion,type WorkerCalculationUpdate} from '@office-ex/sheets';
import {evaluateFormulaArgumentPreview,type FormulaPreviewTarget} from './sheets-formula-preview-evaluator.js';
import type {FormulaArgumentPreview,FormulaArgumentValuePreview} from './formula-assistance-ui.js';
interface PreviewJob extends FormulaPreviewTarget {id:number;revision:number;update?:WorkerCalculationUpdate}
const calculator=new WorkbookCalculator();let snapshot:CalculationVersion|undefined;
const unavailable:FormulaArgumentValuePreview={state:'unsupported',text:''};
self.onmessage=(event:MessageEvent<PreviewJob>)=>{
 const job=event.data;
 try{
  if(job.update)snapshot=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(job.update));
  if(!snapshot||snapshot.revision!==job.revision)throw new Error('Preview revision mismatch');
  self.postMessage({id:job.id,preview:evaluateFormulaArgumentPreview(snapshot.document,job,calculator)});
 }catch{calculator.clear();self.postMessage({id:job.id,preview:{formula:unavailable,function:unavailable,arguments:job.arguments.map(()=>unavailable)} satisfies FormulaArgumentPreview});}
};
