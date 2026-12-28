// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,mkdir,writeFile,readFile,copyFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
test('Same-run staged font assets preserve tracked notices and fail closed on missing/mismatched bytes',async()=>{
 const root=await mkdtemp(join(tmpdir(),'ex-office-staged-fonts-'));
 try{
  const dir=join(root,'assets/fonts'),stage=join(root,'stage'),scripts=join(root,'scripts');
  await mkdir(dir,{recursive:true});await mkdir(stage);await mkdir(scripts);
  const bytes=Buffer.from('pinned fixture'),sha256=createHash('sha256').update(bytes).digest('hex');
  const list=Array.from({length:10},(_,i)=>({file:'resource-'+i+'.ttf',source:'https://raw.githubusercontent.com/notofonts/noto-fonts/'+'a'.repeat(40)+'/resource-'+i+'.ttf',bytes:bytes.length,sha256}));
  await writeFile(join(dir,'manifest.json'),JSON.stringify({version:1,files:list.slice(0,8),notices:list.slice(8)}));
  for(const f of list)await writeFile(join(stage,f.file),bytes);
  for(const f of list.slice(8))await writeFile(join(dir,f.file),bytes);
  await copyFile(resolve('scripts/setup-fonts.mjs'),join(scripts,'setup-fonts.mjs'));
  const run=()=>spawnSync(process.execPath,[join(scripts,'setup-fonts.mjs'),'--offline','--source-dir='+stage],{encoding:'utf8'});
  const good=run();assert.equal(good.status,0,good.stderr);
  for(const f of list)assert.deepEqual(await readFile(join(dir,f.file)),bytes);
  await writeFile(join(stage,list[9]!.file),Buffer.alloc(bytes.length));
  const bad=run();assert.notEqual(bad.status,0);assert.match(bad.stderr,/Staged resource hash\/size mismatch/);
  assert.deepEqual(await readFile(join(dir,list[9]!.file)),bytes);
  await rm(join(stage,list[9]!.file));
  const missing=run();assert.notEqual(missing.status,0);assert.match(missing.stderr,/ENOENT/);
 }finally{await rm(root,{recursive:true,force:true});}
});
