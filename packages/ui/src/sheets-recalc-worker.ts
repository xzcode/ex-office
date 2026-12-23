import {asFailure} from '@office-ex/contracts';
import {WorkbookCalculator,applyCalculationUpdate,unpackWorkerCalculationUpdate,type CalculationVersion,type WorkerCalculationUpdate,type CalculatedValue} from '@office-ex/sheets';
interface Job {id:number;revision:number;update:WorkerCalculationUpdate;maxRows?:number;maxColumns?:number;cachedValues?:[string,CalculatedValue][];cachedSources?:[string,string][]}
const calculator=new WorkbookCalculator();
let previous:CalculationVersion|undefined,cachedValues=new Map<string,CalculatedValue>(),cachedSources=new Map<string,string>();
self.onmessage=(event:MessageEvent<Job>)=>{
 const job=event.data;
 try{
  const update=unpackWorkerCalculationUpdate(job.update),candidate=applyCalculationUpdate(previous,update);
  if(candidate.revision!==job.revision)throw new Error('Calculation revision mismatch');
  if(update.kind==='full'||job.cachedValues!==undefined)cachedValues=new Map(job.cachedValues??[]);
  if(update.kind==='full'||job.cachedSources!==undefined)cachedSources=new Map(job.cachedSources??[]);
  const result=calculator.calculate(candidate.document,{maxSteps:2_000_000,maxRows:job.maxRows,maxColumns:job.maxColumns,maxDepth:128,now:()=>performance.now(),deadline:performance.now()+10_000,cachedValues,cachedSources});
  previous=candidate;
  self.postMessage({id:job.id,revision:job.revision,ok:true,cells:[...result.cells],computedCells:result.computedCells,steps:result.steps});
 }catch(error){previous=undefined;calculator.clear();self.postMessage({id:job.id,revision:job.revision,ok:false,error:asFailure(error)});}
};
