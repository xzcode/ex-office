// SPDX-License-Identifier: MIT
import {WorkbookCalculator,applyCalculationUpdate,unpackWorkerCalculationUpdate,type WorkerCalculationUpdate,type AuditCell} from '@office-ex/sheets';
self.onmessage=(event:MessageEvent<{update:WorkerCalculationUpdate;cell:AuditCell;maxRows:number;maxColumns:number}>)=>{
 try{
  const {update,cell,maxRows,maxColumns}=event.data;
  const version=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(update));
  const result=new WorkbookCalculator().calculate(version.document,{traceCell:cell,maxRows,maxColumns,maxSteps:2_000_000,maxDepth:96,now:()=>performance.now(),deadline:performance.now()+1800});
  const final=result.get(cell.sheetId,cell.row,cell.column);
  self.postMessage({ok:true,trace:result.trace,final:{state:final.state,value:final.value,reason:final.reason,...final.array?{rows:final.array.rows,columns:final.array.columns}:{}}});
 }catch{self.postMessage({ok:false});}
};
