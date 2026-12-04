// SPDX-License-Identifier: MIT
// Serialize physical writes across the independently running suite/editors.
// A private local hard link publishes complete ownership metadata atomically.
import { randomUUID } from 'node:crypto';
import { mkdir, open, link, lstat, readFile, unlink } from 'node:fs/promises';
import { join } from 'node:path';
import { OfficeError } from '@office-ex/contracts';

const code=(error:unknown)=>(error as NodeJS.ErrnoException)?.code;
const conflict=()=>new OfficeError('conflict','Another EX Office application is saving a document; retry the save');
function alive(pid:number):boolean{
 try{process.kill(pid,0);return true;}catch(error){return code(error)!=='ESRCH';}
}
async function deadOwner(path:string):Promise<boolean>{
 try{
  const info=await lstat(path);if(!info.isFile()||info.isSymbolicLink()||info.size>512)return false;
  const value=JSON.parse(await readFile(path,'utf8'));
  return Number.isSafeInteger(value.pid)&&value.pid>0&&typeof value.nonce==='string'&&!alive(value.pid);
 }catch{return false;}
}
export async function withProfileWriteLock<T>(root:string,work:()=>Promise<T>):Promise<T>{
 const dir=join(root,'write-coordination');await mkdir(dir,{recursive:true,mode:0o700});
 const info=await lstat(dir);if(!info.isDirectory()||info.isSymbolicLink())throw new OfficeError('unsafe','Invalid local write coordination directory');
 const nonce=randomUUID(),candidate=join(dir,nonce+'.claim'),lock=join(dir,'write.lock'),reap=join(dir,'reap.lock');
 const handle=await open(candidate,'wx',0o600);
 try{await handle.writeFile(JSON.stringify({pid:process.pid,nonce}));await handle.sync();}finally{await handle.close();}
 let acquired=false;
 try{
  try{await link(candidate,lock);acquired=true;}
  catch(error){
   if(code(error)!=='EEXIST')throw error;
   if(!await deadOwner(lock))throw conflict();
   // Only one reaper may remove an abandoned lock. Recheck after
   // obtaining the reaper lock; never remove a live writer's claim.
   let reaper:Awaited<ReturnType<typeof open>>;
   try{reaper=await open(reap,'wx',0o600);}catch(e){if(code(e)==='EEXIST')throw conflict();throw e;}
   try{
    if(!await deadOwner(lock))throw conflict();
    await unlink(lock);
    try{await link(candidate,lock);acquired=true;}catch(e){if(code(e)==='EEXIST')throw conflict();throw e;}
   }finally{await reaper.close();await unlink(reap);}
  }
  return await work();
 }finally{
  if(acquired)await unlink(lock);
  await unlink(candidate).catch(()=>{});
 }
}
