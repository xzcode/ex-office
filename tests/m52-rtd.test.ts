// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,writeFile,rename,symlink,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {validateLocalRtdFeed,type LocalRtdFeed,LOCAL_RTD_MAX_BYTES} from '@office-ex/contracts';
import {createDocument,DocumentSession,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,planLocalRtdFeed,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {openSheetsXlsx,writeSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {LocalFeedAuthority} from '../apps/desktop/src/local-feed-authority.js';
import {assertIpcArity} from '../apps/desktop/src/ipc-policy.js';
const str=(value:string)=>({kind:'string' as const,value});
const num=(value:number)=>({kind:'number' as const,value});
const f=(source:string)=>({kind:'formula' as const,source});
const feed=(price:number):LocalRtdFeed=>({version:1,name:'Market',topicCount:2,entries:[{topics:['BTC','Price'],value:price},{topics:['ETH','Price'],value:1234},{topics:['BTC','Open'],value:true}]});
const formula='=RTD("EXOffice.LocalFeed","","Market","BTC","Price")';
function book(){
 const d=createDocument('sheets','rtd-source');const s=d.sheets[0]!;s.name='Cache';
 for(const [i,v]of ['Topic1','Topic2','Value'].entries())s.cells['1:'+(i+1)]={value:str(v)};
 s.cells['2:1']={value:str('BTC')};s.cells['2:2']={value:str('Price')};s.cells['2:3']={value:num(10)};
 s.cells['9:1']={value:str('unrelated')};
 d.definedNames=[{name:'EXRTD_Market',source:'=Cache!$A$1:$C$5'}];
 d.sheets.push({id:'report',name:'Report',cells:{'1:1':{value:f(formula)},'1:2':{value:f('=A1*2')}},rows:{},columns:{},merges:[]});
 return d;
}
test('RTD evaluates actual retained data, applies a bounded live snapshot transaction, propagates and roundtrips',()=>{
 const d=book(),session=new DocumentSession(d),c=new WorkbookCalculator();
 assert.deepEqual(c.calculate(session.snapshot().document as typeof d).get('report',1,1).value,num(10));
 const before=session.snapshot(),p=planLocalRtdFeed(before,feed(42));assert.equal(p.name,'EXRTD_Market');assert.ok(p.command);
 session.execute(p.command!);
 const after=session.snapshot(),r=c.calculate(after.document as typeof d);
 assert.deepEqual(r.get('report',1,1).value,num(42));assert.deepEqual(r.get('report',1,2).value,num(84));
 assert.deepEqual(r.evaluate('report','=RTD("EXOffice.LocalFeed",,"Market","BTC","Open")').value,{kind:'boolean',value:true});
 assert.deepEqual(r.evaluate('report','=RTD("EXOffice.LocalFeed","","Market","Missing","Price")').value,{kind:'error',value:'#N/A'});
 assert.equal(r.evaluate('report','=RTD("Excel.COM.AddIn","","Market","Price")').state,'unsupported');
 assert.equal(r.evaluate('report','=RTD("Excel.COM.AddIn","","Topic")').state,'unsupported');
 assert.equal(r.evaluate('report','=RTD("EXOffice.LocalFeed","remote-server","Market","Price")').state,'unsupported');
 assert.equal(planLocalRtdFeed(after,feed(42)).command,undefined);
 assert.equal((after.document as typeof d).sheets[0]!.cells['9:1']!.value.kind,'string');
 const prior=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,before.document as typeof d,1)));
 const delta=unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(prior,after.document as typeof d,2));
 assert.deepEqual(new WorkbookCalculator().calculate(applyCalculationUpdate(prior,delta).document).get('report',1,2).value,num(84));
 const bytes=writeSheetsXlsx(after.document as typeof d),opened=openSheetsXlsx(bytes,d.documentId),report=opened.document.sheets[1]!;
 assert.deepEqual(new Map(opened.cachedValues).get(report.id+'!1:1'),num(42));
 assert.deepEqual(new WorkbookCalculator().calculate(opened.document).get(report.id,1,2).value,num(84));
 assert.equal([...openOpc(bytes).parts.keys()].some(p=>p.includes('connections.xml')),false);
 assert.deepEqual(saveSheetsXlsx(bytes,opened.document),bytes);
 session.undo();assert.deepEqual(c.calculate(session.snapshot().document as typeof d).get('report',1,1).value,num(10));
});
test('RTD data admission and exact range ownership fail closed',()=>{
 for(const v of [
  {...feed(1),name:'../bad'},
  {...feed(1),topicCount:0},
  {...feed(1),entries:[{topics:['a','b'],value:1},{topics:['a','b'],value:2}]},
  {...feed(1),entries:[{topics:['a','b'],value:{url:'file:///etc/passwd'}}]},
  {...feed(1),entries:[{topics:['a','b'],value:Infinity}]},
  {...feed(1),extra:'ignored'}
 ])assert.throws(()=>validateLocalRtdFeed(v));
 const base=book();const bads=[(d:typeof base)=>{d.definedNames=[];},(d:typeof base)=>{d.sheets[0]!.cells['4:3']={value:num(999)};},(d:typeof base)=>{d.sheets[0]!.cells['2:3']={value:f('=1')};},(d:typeof base)=>{d.sheets[0]!.cells['1:1']={value:str('Incorrect')};},(d:typeof base)=>{d.sheets[0]!.merges=[{row:2,column:1,rowCount:1,columnCount:2}];},(d:typeof base)=>{d.definedNames![0]!.source='=Cache!$A$1:$C$2';}];
 for(const change of bads){const d=structuredClone(base);change(d);assert.throws(()=>planLocalRtdFeed(new DocumentSession(d).snapshot(),feed(42)));}
 for(const channel of ['office:rtd-connect','office:rtd-read','office:rtd-disconnect']){
  assert.doesNotThrow(()=>assertIpcArity(channel,['book']));assert.throws(()=>assertIpcArity(channel,['book','/arbitrary/path']),{code:'invalid'});
 }
});
test('native local feed authority reads actual changed files, is window/document scoped, and revokes',async()=>{
 const dir=await mkdtemp(join(tmpdir(),'ex-rtd-authority-'));
 try{
  let now=1000;const auth=new LocalFeedAuthority(()=>now),file=join(dir,'market.json');
  await writeFile(file,JSON.stringify(feed(10)));
  const attached=await auth.connect(1,'book',file);assert.equal(attached.feed.entries[0]!.value,10);assert.equal(attached.fileName,'market.json');
  await assert.rejects(auth.read(2,'book'),{code:'unsafe'});await assert.rejects(auth.read(1,'another'),{code:'unsafe'});
  assert.equal(await auth.read(1,'book'),null);
  const fresh=join(dir,'fresh.json');await writeFile(fresh,JSON.stringify(feed(99)));await rename(fresh,file);
  now+=2000;assert.equal((await auth.read(1,'book'))!.feed.entries[0]!.value,99);
  auth.release(1,'book');await assert.rejects(auth.read(1,'book'),{code:'unsafe'});
  await writeFile(file,JSON.stringify(feed(8)));await auth.connect(1,'book',file);auth.releaseWindow(1);await assert.rejects(auth.read(1,'book'),{code:'unsafe'});
  await writeFile(file,'x'.repeat(LOCAL_RTD_MAX_BYTES+1));await assert.rejects(auth.connect(1,'book',file),{code:'limit'});
  await writeFile(file,JSON.stringify(feed(8)));
  if(process.platform!=='win32'){const link=join(dir,'link.json');await symlink(file,link);await assert.rejects(auth.connect(1,'book',link),{code:'unsafe'});}
  await auth.connect(1,'book',file);await writeFile(file,JSON.stringify({...feed(8),name:'Other'}));now+=2000;await assert.rejects(auth.read(1,'book'),{code:'conflict'});
 }finally{await rm(dir,{recursive:true,force:true});}
});

