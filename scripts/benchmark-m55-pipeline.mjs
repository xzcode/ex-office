// SPDX-License-Identifier: MIT
// Diagnostic stage profile only. Native QA-05 budgets use the desktop benchmark.
import {writeFile,mkdir} from 'node:fs/promises';
import {dirname,resolve} from 'node:path';
import {cpus,totalmem} from 'node:os';
import {createDocument,DocumentSession} from '@office-ex/core';
import {writeSheetsXlsx} from '@office-ex/ooxml';
import {inspectForEditor} from '@office-ex/format-service';
import {createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate,WorkbookCalculator} from '@office-ex/sheets';
const document=createDocument('sheets','m55-stage-profile');
for(let r=1;r<=10000;r++)for(let c=1;c<=10;c++)document.sheets[0].cells[r+':'+c]={value:c===10&&r<=1000?{kind:'formula',source:'=$A$1+'+r}:{kind:'number',value:r*c}};
const bytes=writeSheetsXlsx(document),samples=[];
async function sample(index){
 const stages={},clock=()=>performance.now();let t=clock();
 const inspection=await inspectForEditor(bytes,'m55-100k.xlsx','stage-'+index);stages.inspectMs=clock()-t;
 if(!inspection.editableSheets)throw new Error('Expected editable100k fixture');
 t=clock();const clone=structuredClone(inspection.editableSheets);stages.cloneToRendererMs=clock()-t;
 t=clock();const session=new DocumentSession(clone,{saved:true});stages.sessionValidationCopyMs=clock()-t;
 t=clock();const update=createWorkerCalculationUpdate(undefined,session.snapshot().document,0);stages.workerPackMs=clock()-t;
 t=clock();const unpacked=unpackWorkerCalculationUpdate(update),version=applyCalculationUpdate(undefined,unpacked);stages.workerUnpackMs=clock()-t;
 t=clock();const result=new WorkbookCalculator().calculate(version.document,{maxSteps:2000000,maxRows:1048576,maxColumns:16384,maxDepth:128});stages.initialCalculationMs=clock()-t;
 if(result.computedCells!==1000)throw new Error('Expected1000 formula cells');
 stages.totalStagesMs=Object.values(stages).reduce((a,b)=>a+b,0);stages.rssAfterMiB=process.memoryUsage().rss/1048576;
 session.close();return stages;
}
for(let i=0;i<5;i++){const value=await sample(i);samples.push(value);console.log(JSON.stringify({sample:i+1,...value}));}
const summary={};for(const key of Object.keys(samples[0])){const values=samples.map(s=>s[key]).sort((a,b)=>a-b);summary[key]={median:values[2],maximum:values[4]};}
const report={scope:'Node pipeline diagnostic; not native first-paint, IPC, frame latency, process-tree peak, or QA-05 acceptance',fixture:{rows:10000,columns:10,storedCells:100000,formulas:1000,sourceBytes:bytes.byteLength,formula:'=$A$1+row in J1:J1000'},runtime:{node:process.version,platform:process.platform,arch:process.arch,cpu:cpus()[0]?.model,logicalCpus:cpus().length,ramGiB:totalmem()/1073741824},samples,summary};
const output=resolve(process.env.OFFICE_EX_PIPELINE_OUTPUT??'out/m55/sheets-pipeline-profile.json');await mkdir(dirname(output),{recursive:true});await writeFile(output,JSON.stringify(report,null,2)+'\n');console.log(JSON.stringify({summary}));
