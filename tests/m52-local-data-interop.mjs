// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {DocumentSession} from '@office-ex/core';
import {WorkbookCalculator,planLocalRtdFeed} from '@office-ex/sheets';
import {openSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
const root=process.argv[2],str=value=>({kind:'string',value}),num=value=>({kind:'number',value});
for(const system of ['1900','1904']){
 const bytes=new Uint8Array(await readFile(join(root,'source-'+system+'.xlsx')));
 const opened=openSheetsXlsx(bytes,'m52-local-'+system),d=opened.document,report=d.sheets[2];
 assert.equal(d.dateSystem,system);assert.deepEqual(saveSheetsXlsx(bytes,d),bytes);
 const c=new WorkbookCalculator(),initial=c.calculate(d);
 for(const [col,value]of [str('East region'),str('All regions'),num(2),str('West'),num(40),str('Jo'),str('Goal'),num(37),num(12)].entries())assert.deepEqual(initial.get(report.id,1,col+1).value,value,'initial '+(col+1));
 const next=structuredClone(d);next.sheets[0].cells['3:3']={value:num(100)};
 const session=new DocumentSession(next),plan=planLocalRtdFeed(session.snapshot(),{version:1,name:'Market',topicCount:1,entries:[{topics:['Price'],value:55}]});
 assert.ok(plan.command);session.execute(plan.command);
 const out=saveSheetsXlsx(bytes,session.snapshot().document),reopened=openSheetsXlsx(out,d.documentId);
 assert.equal(reopened.document.sheets[1].cells['2:2'].value.value,55);
 assert.deepEqual(new Map(reopened.cachedValues).get(reopened.document.sheets[2].id+'!1:9'),num(55));
 assert.deepEqual(openOpc(bytes).parts.get('xl/workbook.xml'),openOpc(out).parts.get('xl/workbook.xml'));
 await writeFile(join(root,'edited-'+system+'.xlsx'),out);
 const foreign=new Uint8Array(await readFile(join(root,'external-'+system+'.xlsx'))),o=openSheetsXlsx(foreign,'foreign-'+system);
 const f=o.document.sheets[0],r=new WorkbookCalculator().calculate(o.document,{cachedValues:new Map(o.cachedValues)});
 assert.equal(r.get(f.id,1,1).state,'unsupported');assert.deepEqual(r.get(f.id,1,1).value,num(99));
 assert.equal(r.get(f.id,2,1).state,'unsupported');assert.deepEqual(r.get(f.id,2,1).value,num(42));
 assert.deepEqual(saveSheetsXlsx(foreign,o.document),foreign);
 const edit=structuredClone(o.document);edit.sheets[0].cells['3:1']={value:num(1)};
 assert.throws(()=>saveSheetsXlsx(foreign,edit),{code:'unsupported'});
}

