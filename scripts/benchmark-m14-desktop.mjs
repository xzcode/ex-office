// SPDX-License-Identifier: MIT
/** Diagnostic native Electron measurements on generated fixtures. No user data.
 * Cold means a fresh process/profile, not an evicted OS filesystem cache. */
import {_electron as electron} from 'playwright-core';
import assert from 'node:assert/strict';
import {mkdtemp,mkdir,writeFile,readFile,readdir,rm,stat,copyFile} from 'node:fs/promises';
import {tmpdir,cpus,totalmem,release} from 'node:os';
import {join,resolve} from 'node:path';
import {performance} from 'node:perf_hooks';
import {createHash} from 'node:crypto';
import {gzipSync} from 'node:zlib';
import {createDocument} from '@office-ex/core';
import {writeWriterDocx,writeSheetsXlsx,writeSlidesPptx} from '@office-ex/ooxml';
import {editorLaunchers,editorArgument} from './editor-launchers.mjs';

const preflight=process.env.OFFICE_EX_BENCH_PREFLIGHT==='1',repetitions=preflight?1:Number(process.env.OFFICE_EX_BENCH_REPETITIONS??5);
assert(Number.isInteger(repetitions)&&repetitions>=(preflight?1:5)&&repetitions<=10,'Use 5–10 measured repetitions (or explicit one-run preflight)');
const selected=process.env.OFFICE_EX_BENCH_EDITOR??'all';assert(['all','writer','sheets','slides'].includes(selected),'Unknown benchmark editor');
const output=resolve(process.env.OFFICE_EX_BENCH_OUTPUT??'out/m14/desktop.json');
const work=await mkdtemp(join(tmpdir(),'oex-m14-perf-'));
const source=process.env.OFFICE_EX_SOURCE_SHA??null;
if(source)assert(/^[a-f0-9]{40}$/.test(source),'Invalid source revision');
const result={schema:1,sourceRevision:source,scope:'Sandboxed Electron, generated native modern-format fixtures, fresh process/profile cold runs; warm open uses an identical separate file in the same process. Previous window is closed after open. Peak RSS includes temporary two-window overlap; single-document RSS is a sampled value, not a peak. OS cache is not flushed. Not formal QA-05 certification.',node:process.version,platform:process.platform,arch:process.arch,os:release(),cpu:cpus()[0]?.model,logicalCpus:cpus().length,memoryBytes:totalmem(),headless:process.env.OFFICE_EX_HEADLESS==='1',repetitions,preflight,selected,fixtures:{},build:{},editors:{},startedAt:new Date().toISOString()};
const hash=b=>createHash('sha256').update(b).digest('hex');
const stats=samples=>{const sorted=[...samples].sort((a,b)=>a-b);return {samples,median:sorted[Math.floor(sorted.length/2)],p95:sorted[Math.ceil(sorted.length*.95)-1],max:sorted.at(-1)};};
const round=n=>Math.round(n*100)/100;
let app;
const env={...process.env};delete env.ELECTRON_RUN_AS_NODE;
async function saveFixture(kind,ext,bytes,details){
 const path=join(work,kind+'.'+ext);await writeFile(path,bytes);
 result.fixtures[kind]={...details,format:ext,bytes:bytes.length,sha256:hash(bytes)};
 return path;
}
// Aggregate the RSS of the main process and its live descendants on Linux.
// Shared pages are counted per process; this is RSS, not private/unique memory.
async function linuxRss(rootPid){
 if(process.platform!=='linux')return undefined;
 const entries=(await readdir('/proc')).filter(s=>/^\d+$/.test(s)),nodes=new Map();
 for(const batch of Array.from({length:Math.ceil(entries.length/64)},(_,i)=>entries.slice(i*64,(i+1)*64))){
  await Promise.all(batch.map(async pid=>{try{
   const status=await readFile('/proc/'+pid+'/status','utf8'),ppid=Number(/^PPid:\s+(\d+)/m.exec(status)?.[1]),rss=Number(/^VmRSS:\s+(\d+)\s+kB/m.exec(status)?.[1]??0);
   if(Number.isSafeInteger(ppid))nodes.set(Number(pid),{ppid,rss});
  }catch{/* a process may exit during sampling */}}));
 }
 const included=new Set([rootPid]);let changed=true;
 while(changed){changed=false;for(const [pid,n]of nodes)if(!included.has(pid)&&included.has(n.ppid)){included.add(pid);changed=true;}}
 if(!nodes.has(rootPid))return undefined;
 return [...included].reduce((n,pid)=>n+(nodes.get(pid)?.rss??0),0)*1024;
}
try{
 const files=[];
 for(const dir of ['dist/desktop','dist/ui'])for(const name of (await readdir(dir)).sort()){
  const path=join(dir,name);if((await stat(path)).isFile()&&/\.(js|cjs)$/.test(name)){
   const b=await readFile(path);files.push({path,bytes:b.length,gzipBytes:gzipSync(b,{level:9}).length,sha256:hash(b)});
  }
 }
 result.build={files,bytes:files.reduce((n,f)=>n+f.bytes,0),gzipBytes:files.reduce((n,f)=>n+f.gzipBytes,0)};
 const d=createDocument('writer','m14-docx','Writer performance');
 d.sections[0].blocks=Array.from({length:20},(_,i)=>[
  ...(i?[{type:'page-break',id:'break-'+i}]:[]),
  {type:'paragraph',id:'paragraph-'+i,runs:[{type:'text',id:'run-'+i,text:'Page '+(i+1)+' — '+('The document contains editable text and ordinary formatting. '.repeat(16))}],style:{spaceAfter:127000}}
 ]).flat();
 const w=selected==='all'||selected==='writer'?await saveFixture('writer','docx',writeWriterDocx(d),{pages:20}):undefined;
 const b=createDocument('sheets','m14-xlsx','Sheets performance'),s=b.sheets[0];
 if(selected==='all'||selected==='sheets')for(let row=1;row<=10000;row++)for(let col=1;col<=10;col++)s.cells[row+':'+col]={value:{kind:'number',value:(row-1)*10+col}};
 // Retain exactly 100k occupied cells; one thousand dependent formulas.
 if(selected==='all'||selected==='sheets')for(let row=1;row<=1000;row++)s.cells[row+':2']={value:{kind:'formula',source:'=$A$1+'+row}};
 const x=selected==='all'||selected==='sheets'?await saveFixture('sheets','xlsx',writeSheetsXlsx(b),{cells:100000,dependentFormulas:1000}):undefined;
 const p=createDocument('slides','m14-pptx','Slides performance');
 p.slides=Array.from({length:30},(_,i)=>({id:'slide-'+(i+1),background:{kind:'rgba',red:255,green:255,blue:255,alpha:255},shapes:Array.from({length:10},(_,j)=>({id:'shape-'+i+'-'+j,type:'text',geometry:{x:127000+(j%2)*4800000,y:127000+Math.floor(j/2)*800000,width:4400000,height:450000,rotation:0},runs:[{id:'run-'+i+'-'+j,type:'text',text:'Report slide '+(i+1)+' line '+(j+1)}]}))}));
 const ppt=selected==='all'||selected==='slides'?await saveFixture('slides','pptx',writeSlidesPptx(p),{slides:30,shapes:300}):undefined;
 const fixtures={writer:w,sheets:x,slides:ppt};
 await mkdir(resolve(output,'..'),{recursive:true});
 async function checkpoint(){await writeFile(output,JSON.stringify(result,null,2)+'\n');}
 for(const editor of editorLaunchers.filter(e=>selected==='all'||e.kind===selected)){
  const measurements={coldLaunchMs:[],firstOpenMs:[],warmReopenMs:[],peakRssBytes:[],singleDocumentRssBytes:[],scrollFrameMs:[],recalculationMs:[]};result.editors[editor.kind]=measurements;
  for(let i=0;i<repetitions;i++){
   const profile=join(work,editor.kind+'-'+i);await mkdir(profile);
   let peak=0,monitor,measuring;
   const start=performance.now();
   app=await electron.launch({args:[...(result.headless?['--headless','--ozone-platform=headless']:[]),resolve('apps/desktop'),editorArgument(editor)],chromiumSandbox:true,env:{...env,OFFICE_EX_PROFILE_DIR:profile},timeout:30000});
   let page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]',{timeout:30000});
   measurements.coldLaunchMs.push(round(performance.now()-start));
   const native=await app.evaluate(({BrowserWindow})=>({pid:process.pid,prefs:BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences()}));
   assert(native.prefs.sandbox&&native.prefs.contextIsolation&&!native.prefs.nodeIntegration&&native.prefs.webSecurity);
   const errors=[];const watch=p=>p.on('pageerror',e=>errors.push(String(e)));watch(page);
   const sample=async()=>{const rss=await linuxRss(native.pid);if(rss!==undefined)peak=Math.max(peak,rss);};
   await sample();console.log(JSON.stringify({editor:editor.kind,run:i+1,stage:'launched',ms:measurements.coldLaunchMs.at(-1)}),null,0);
   if(process.platform==='linux')monitor=setInterval(()=>{if(!measuring)measuring=sample().finally(()=>{measuring=undefined;});},250);
   try{
    const warm=join(work,editor.kind+'-warm-'+i+'.'+editor.format);
    await copyFile(fixtures[editor.kind],warm);
    async function open(file){
     await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},file);
     const prior=page,opened=app.waitForEvent('window',{timeout:60000}),start=performance.now();
     await prior.locator('#open').click();
     page=await opened;watch(page);await page.waitForSelector('body[data-ready=true]',{timeout:60000});
     try{
      if(editor.kind==='writer'){
       await page.waitForFunction(()=>Number(document.querySelector('.writer-native-workspace')?.dataset.pages)===20&&document.querySelector('#writer-page-input'),null,{timeout:60000});
      }else if(editor.kind==='sheets'){
       await page.waitForFunction(()=>document.querySelector('#sheets-workspace')?.dataset.calculating==='false'&&document.querySelector('[data-address=A1]')?.textContent==='1'&&document.querySelector('[data-address=B1]')?.textContent==='2',null,{timeout:60000});
      }else{
       await page.waitForFunction(()=>document.querySelectorAll('.slides-thumbnail[data-slide-id]').length===30&&document.querySelector('#slide-canvas')?.textContent?.includes('Report slide 1 line 1'),null,{timeout:60000});
      }
     }catch(error){
      const state=await page.evaluate(()=>({title:document.title,notice:document.querySelector('#message')?.textContent,ready:document.body.dataset.ready,pages:document.querySelector('.writer-native-workspace')?.dataset.pages,calc:document.querySelector('#sheets-workspace')?.dataset.calculating,status:document.querySelector('#document-status')?.textContent,cell:document.querySelector('[data-address=B1]')?.textContent}));
      throw new Error('Open '+editor.kind+' '+JSON.stringify(state)+' '+error);
     }
     const elapsed=round(performance.now()-start);
     // Close the old, unmodified document using its actual native close path.
     const closed=prior.waitForEvent('close',{timeout:15000});
     await prior.evaluate(()=>window.close());await closed;
     assert.equal(app.windows().length,1,'Only one document window should remain');
     return elapsed;
    }
    const oneRss=async()=>{const value=await linuxRss(native.pid);if(value!==undefined)measurements.singleDocumentRssBytes.push(value);};
    measurements.firstOpenMs.push(await open(fixtures[editor.kind]));await sample();await oneRss();
    console.log(JSON.stringify({editor:editor.kind,run:i+1,stage:'first-open',ms:measurements.firstOpenMs.at(-1)}),null,0);
    measurements.warmReopenMs.push(await open(warm));await sample();await oneRss();
    if(editor.kind==='sheets'){
     const scroll=page.locator('#sheets-scroll');
     const frames=await scroll.evaluate(async el=>{const samples=[];let previous;for(let j=0;j<70;j++){const t=await new Promise(r=>requestAnimationFrame(r));if(j>=10)samples.push(t-previous);previous=t;el.scrollTop=1000+j*777;}return samples;});
     measurements.scrollFrameMs.push(...frames.map(round));
     const address=page.locator('#sheets-address');await address.fill('A1');await address.press('Enter');
     const start=performance.now();const formula=page.locator('#sheets-formula');await formula.fill('7');await formula.press('Enter');
     await page.waitForFunction(()=>document.querySelector('#sheets-workspace')?.dataset.calculating==='false'&&document.querySelector('[data-address=B1]')?.textContent==='8',null,{timeout:30000});
     measurements.recalculationMs.push(round(performance.now()-start));
    }
    await sample();await oneRss();assert.deepEqual(errors,[]);
    console.log(JSON.stringify({editor:editor.kind,run:i+1,launchMs:measurements.coldLaunchMs.at(-1),openMs:measurements.firstOpenMs.at(-1),warmMs:measurements.warmReopenMs.at(-1),rssMiB:peak?round(peak/1048576):null}),null,0);
   }finally{
    if(monitor)clearInterval(monitor);
    if(measuring)await measuring;
    if(peak)measurements.peakRssBytes.push(peak);
    await app.close();app=undefined;await checkpoint();
   }
  }
  for(const [k,v]of Object.entries(measurements))measurements[k]=v.length?stats(v):null;await checkpoint();
 }
 result.completedAt=new Date().toISOString();
}catch(error){result.failure=String(error);throw error;}
finally{
 if(app)await app.evaluate(({app})=>app.exit()).catch(()=>{});
 await mkdir(resolve(output,'..'),{recursive:true});await writeFile(output,JSON.stringify(result,null,2)+'\n');
 await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:100});
}
