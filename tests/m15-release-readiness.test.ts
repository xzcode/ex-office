// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtempSync,mkdirSync,writeFileSync,readFileSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {spawnSync} from 'node:child_process';
const script=resolve('scripts/release-readiness.mjs');
const root=resolve('.');
test('M15 formal release rejects missing or stale revision evidence and development versions',()=>{
 const cwd=mkdtempSync(join(tmpdir(),'oex-release-policy-'));
 try{
  const sha='a'.repeat(40),oldSha='b'.repeat(40);
  const matrix=JSON.parse(readFileSync(join(root,'docs/specs/features.json'),'utf8'));
  for(const f of matrix.features)f.status='verified';
  mkdirSync(join(cwd,'docs/specs'),{recursive:true});
  writeFileSync(join(cwd,'docs/specs/features.json'),JSON.stringify(matrix));
  const evidence=JSON.parse(readFileSync(join(root,'docs/verification/m5/release-gates.json'),'utf8'));
  for(const gate of evidence.gates){gate.status='passed';gate.sourceRevision=sha;gate.evidence=['synthetic-test-only'];}
  const evidencePath=join(cwd,'candidate-evidence.json');
  const run=(version:string,revision?:string)=>{
   writeFileSync(join(cwd,'package.json'),JSON.stringify({version}));
   writeFileSync(evidencePath,JSON.stringify(evidence));
   const env:NodeJS.ProcessEnv={...process.env,OFFICE_EX_RELEASE_EVIDENCE:evidencePath};
   delete env.GITHUB_SHA;delete env.OFFICE_EX_SOURCE_SHA;
   if(revision)env.OFFICE_EX_SOURCE_SHA=revision;
   const child=spawnSync(process.execPath,[script,'--require-formal'],{cwd,env,encoding:'utf8'});
   assert.equal(child.error,undefined);
   const result=JSON.parse(child.stdout);
   return {status:child.status,result};
  };
  assert.equal(run('1.0.0',sha).status,0);
  assert.equal(run('1.0.0').status,1);
  const stale=run('1.0.0',oldSha);assert.equal(stale.status,1);assert.equal(stale.result.blockers.length,9);
  assert.equal(run('1.0.0-dev.9',sha).status,1);
  evidence.gates[0].status='blocked';assert.equal(run('1.0.0',sha).status,1);
 }finally{rmSync(cwd,{recursive:true,force:true});}
});
