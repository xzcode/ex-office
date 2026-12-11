// SPDX-License-Identifier: MIT
/** Isolated transport comparison. Uses the same immutable cell identities
 * in both delta paths; a shallow detached root disables only provenance. */
import {createDocument,DocumentSession} from '@office-ex/core';
import {createCalculationUpdate,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate,setCells} from '@office-ex/sheets';
import {performance} from 'node:perf_hooks';
import {mkdir,writeFile} from 'node:fs/promises';
import {resolve,dirname} from 'node:path';
import assert from 'node:assert/strict';
const d=createDocument('sheets','m14-transport-benchmark'),sheet=d.sheets[0];
for(let r=1;r<=10000;r++)for(let c=1;c<=10;c++)sheet.cells[r+':'+c]={value:{kind:'number',value:(r-1)*10+c}};
for(let r=1;r<=1000;r++)sheet.cells[r+':2']={value:{kind:'formula',source:'=$A$1+'+r}};
const session=new DocumentSession(d,{saved:true}),first=session.snapshot();
session.execute(setCells(first,sheet.id,[{row:1,column:1,cell:{value:{kind:'number',value:7}}}]));
const second=session.snapshot(),prior={document:first.document,revision:first.revision};
const independent={document:{...first.document},revision:first.revision};
const rows=[],timed=f=>{const start=performance.now(),value=f();return [performance.now()-start,value];};
for(let i=0;i<7;i++){
 const r={};
 const ordinary=()=>{const [a,update]=timed(()=>createCalculationUpdate(undefined,first.document,0)),[b,copy]=timed(()=>structuredClone(update)),[c,state]=timed(()=>applyCalculationUpdate(undefined,copy));assert.equal(Object.keys(state.document.sheets[0].cells).length,100000);r.oldFull=a+b+c;r.oldEncode=a;r.oldClone=b;};
 const packed=()=>{const [a,update]=timed(()=>createWorkerCalculationUpdate(undefined,first.document,0));assert.equal(update.kind,'packed-full');r.packedNumericBytes=update.sheets.reduce((n,s)=>n+s.numbers.byteLength,0);r.packedOther=update.sheets.reduce((n,s)=>n+s.other.length,0);const [b,copy]=timed(()=>structuredClone(update,{transfer:update.sheets.map(s=>s.numbers.buffer)})),[c,state]=timed(()=>applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(copy)));assert.equal(Object.keys(state.document.sheets[0].cells).length,100000);r.newFull=a+b+c;r.newEncode=a;r.newTransfer=b;r.newDecode=c;};
 if(i%2){packed();ordinary();}else{ordinary();packed();}
 let a,b;
 const fallback=()=>{const [ms,delta]=timed(()=>createCalculationUpdate(independent,second.document,second.revision));r.fallbackDelta=ms;a=delta;};
 const fast=()=>{const [ms,delta]=timed(()=>createCalculationUpdate(prior,second.document,second.revision));r.provenanceDelta=ms;b=delta;};
 if(i%2){fast();fallback();}else{fallback();fast();}
 assert.deepEqual(a,b);rows.push(r);console.log(JSON.stringify(r));
}
const median=k=>rows.map(r=>r[k]).sort((a,b)=>a-b)[3];
const report={fixture:{cells:100000,formulas:1000},runs:rows,median:Object.fromEntries(Object.keys(rows[0]).map(k=>[k,median(k)])),note:'Same process, seven repetitions, alternating order; same immutable cell identities; structuredClone diagnostic, not Chromium IPC or RSS.'};
const output=resolve(process.env.OFFICE_EX_BENCH_OUTPUT??'out/m14/transport.json');await mkdir(dirname(output),{recursive:true});await writeFile(output,JSON.stringify(report,null,2)+'\n');console.log('MEDIANS '+JSON.stringify(report.median));
