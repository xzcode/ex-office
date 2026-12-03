// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { mkdtemp, mkdir, readFile, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { applicationIdentity,applicationProfile,applicationAcceptsPath,nativeEditorExecutable,commandLineNewDocument } from '../apps/desktop/src/application-identity.js';
import { withProfileWriteLock } from '../apps/desktop/src/profile-write-lock.js';

test('Native executable identity cannot be changed by a command line selector',()=>{
 for(const [exe,kind,name,ext] of [['EX Writer.exe','writer','EX Writer','DOCX'],['EX Sheets','sheets','EX Sheets','xlsx'],['ex-slides','slides','EX Slides','ppt']] as const){
  const identity=applicationIdentity(join('root',exe),[exe,'--ex-editor=writer'],false);
  assert.equal(identity.kind,kind);assert.equal(identity.name,name);assert.equal(identity.appId,'com.officex.preview.'+kind);
  assert.equal(applicationProfile('root',kind),join('root','editors',kind));
  assert(applicationAcceptsPath('test.'+ext,kind));assert(!applicationAcceptsPath('test.pdf',kind));
 }
 assert.equal(applicationIdentity('Office EX.exe',['Office EX.exe','--ex-editor=writer'],false).kind,undefined);
 assert.equal(applicationIdentity('electron',['electron','apps/desktop','--ex-editor=sheets'],true).kind,'sheets');
 assert.equal(applicationProfile('root'),'root');
 assert.equal(nativeEditorExecutable(join('root','Office EX.exe'),'sheets','win32'),join('root','EX Sheets.exe'));
 assert.equal(nativeEditorExecutable(join('root','Office EX.app','Contents','MacOS','Office EX'),'writer','darwin'),join('root','EX Writer.app','Contents','MacOS','EX Writer'));
 assert.equal(nativeEditorExecutable(join('root','office-ex'),'slides','linux'),join('root','ex-slides'));
 assert.deepEqual(commandLineNewDocument(['ex-writer','--ex-new-format=doc'],false,'writer'),{kind:'writer',format:'doc'});
 assert.throws(()=>commandLineNewDocument(['ex-writer','--ex-new-format=xlsx'],false,'writer'));

});
test('Separate applications serialize saves and release the lock on errors',async()=>{
 const root=await mkdtemp(join(tmpdir(),'ex-office-write-lock-'));
 try{
  let release!:()=>void,entered!:()=>void;
  const ready=new Promise<void>(resolve=>entered=resolve),wait=new Promise<void>(resolve=>release=resolve);
  const first=withProfileWriteLock(root,async()=>{entered();await wait;return 42;});
  await ready;
  try{await assert.rejects(withProfileWriteLock(root,async()=>99),{code:'conflict'});}
  finally{release();assert.equal(await first,42);}
  await assert.rejects(withProfileWriteLock(root,async()=>{throw Error('save failed');}),/save failed/);
  assert.equal(await withProfileWriteLock(root,async()=>7),7);
 }finally{await rm(root,{recursive:true,force:true});}
});
