// SPDX-License-Identifier: MIT
/** Only a file selected by a native dialog can become a live source.
 * A producer may atomically replace that exact regular file. No renderer path,
 * URL, directory traversal, symlink, executable or network provider is admitted. */
import {open,lstat,realpath} from 'node:fs/promises';
import {constants} from 'node:fs';
import {basename,dirname,extname,join,isAbsolute} from 'node:path';
import {OfficeError,assert,LOCAL_RTD_MAX_BYTES,validateLocalRtdFeed,type LocalRtdFeed} from '@office-ex/contracts';
interface Source {readonly path:string;readonly parent:string;readonly fileName:string;readonly feedName:string;readonly topicCount:number;lastRead:number;busy:boolean}
export interface LocalFeedSnapshot {readonly fileName:string;readonly feed:LocalRtdFeed}
async function readSource(path:string,parent:string):Promise<LocalRtdFeed>{
 let handle:Awaited<ReturnType<typeof open>>|undefined;
 try{
  assert(await realpath(dirname(path))===parent,'unsafe','RTD source directory changed');
  assert(await realpath(path)===path,'unsafe','RTD source path resolves outside the authorized path');
  const before=await lstat(path);
  assert(before.isFile()&&!before.isSymbolicLink(),'unsafe','RTD source must remain a regular file');
  assert(before.size<=LOCAL_RTD_MAX_BYTES,'limit','RTD source exceeds 256 KiB');
  handle=await open(path,constants.O_RDONLY|(constants.O_NOFOLLOW??0)|(constants.O_NONBLOCK??0));
  const opened=await handle.stat();
  assert(await realpath(dirname(path))===parent,'unsafe','RTD source directory changed while opening');
  assert(opened.isFile()&&opened.dev===before.dev&&opened.ino===before.ino,'unsafe','RTD source identity changed while opening');
  assert(opened.size<=LOCAL_RTD_MAX_BYTES,'limit','RTD source exceeds 256 KiB');
  const bytes=Buffer.alloc(LOCAL_RTD_MAX_BYTES+1);let offset=0;
  while(offset<bytes.length){const read=await handle.read(bytes,offset,bytes.length-offset,offset);if(!read.bytesRead)break;offset+=read.bytesRead;}
  assert(offset<=LOCAL_RTD_MAX_BYTES,'limit','RTD source exceeds 256 KiB');
  const after=await handle.stat();
  assert(after.size===opened.size&&offset===after.size&&after.mtimeMs===opened.mtimeMs&&after.ctimeMs===opened.ctimeMs,'conflict','RTD source changed while reading');
  let input:unknown;
  try{input=JSON.parse(new TextDecoder('utf-8',{fatal:true}).decode(bytes.subarray(0,offset)));}
  catch{throw new OfficeError('invalid','RTD source must contain valid UTF-8 JSON');}
  return validateLocalRtdFeed(input);
 }catch(e){if(e instanceof OfficeError)throw e;throw new OfficeError('io','Unable to read the authorized RTD source');}
 finally{await handle?.close();}
}
export class LocalFeedAuthority{
 readonly #sources=new Map<string,Source>();
 readonly #now:()=>number;
 constructor(now:()=>number=Date.now){this.#now=now;}
 readonly #pending=new Map<string,symbol>();
 #key(windowId:number,documentId:string){return windowId+':'+documentId;}
 async connect(windowId:number,documentId:string,path:string):Promise<LocalFeedSnapshot>{
  const key=this.#key(windowId,documentId);
  assert(!this.#sources.has(key)&&!this.#pending.has(key),'conflict','RTD source is already attached');
  assert(this.#sources.size+this.#pending.size<32,'limit','Too many attached RTD sources');
  assert(isAbsolute(path)&&extname(path).toLowerCase()==='.json','invalid','Select a JSON RTD source');
  const pending=Symbol();this.#pending.set(key,pending);
  try{
   const parent=await realpath(dirname(path)),canonical=join(parent,basename(path)),feed=await readSource(canonical,parent);
   assert(this.#pending.get(key)===pending,'cancelled','RTD attachment was cancelled');
   const source:Source={path:canonical,parent,fileName:basename(path),feedName:feed.name,topicCount:feed.topicCount,lastRead:this.#now(),busy:false};
   this.#sources.set(key,source);
   return {fileName:source.fileName,feed};
  }finally{if(this.#pending.get(key)===pending)this.#pending.delete(key);}
 }
 async read(windowId:number,documentId:string):Promise<LocalFeedSnapshot|null>{
  const key=this.#key(windowId,documentId),source=this.#sources.get(key);
  assert(source,'unsafe','No authorized RTD source for this document');
  if(source.busy||this.#now()-source.lastRead<1000)return null;
  source.busy=true;source.lastRead=this.#now();
  try{
   const feed=await readSource(source.path,source.parent);
   assert(this.#sources.get(key)===source,'cancelled','RTD source was detached');
   assert(feed.name===source.feedName&&feed.topicCount===source.topicCount,'conflict','RTD feed identity or topic count changed');
   return {fileName:source.fileName,feed};
  }finally{source.busy=false;}
 }
 release(windowId:number,documentId:string):void{const k=this.#key(windowId,documentId);this.#pending.delete(k);this.#sources.delete(k);}
 releaseWindow(windowId:number):void{for(const key of [...this.#pending.keys(),...this.#sources.keys()])if(key.startsWith(windowId+':')){this.#pending.delete(key);this.#sources.delete(key);}}
}

