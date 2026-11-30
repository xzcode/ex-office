// SPDX-License-Identifier: MIT
/** A disk-image service may still be busy immediately after create.
 * Retry only the observed transient resource error; a successful native
 * hdiutil verification is always required before an image is distributed. */
import {spawnSync} from 'node:child_process';
import {setTimeout as delay} from 'node:timers/promises';

export async function verifyDmg(path,{invoke=spawnSync,sleep=delay,log=console.log}={}){
 const pauses=[2000,4000,8000];
 for(let attempt=0;;attempt++){
  const result=invoke('hdiutil',['verify',path],{encoding:'utf8',timeout:120000,maxBuffer:4*1024*1024});
  const stdout=result.stdout??'',stderr=result.stderr??'';
  if(stdout)log(stdout.trimEnd());if(stderr)log(stderr.trimEnd());
  if(result.error)throw result.error;
  if(result.status===0&&!result.signal)return;
  const busy=result.status!==null&&!result.signal&&/hdiutil:\s*verify failed\s*-\s*Resource temporarily unavailable/i.test(stderr+'\n'+stdout);
  if(!busy||attempt>=pauses.length)throw Error('DMG verification failed: '+(stderr.trim()||stdout.trim()||result.signal||result.status));
  log('Transient disk-image service error; retrying native verification ('+(attempt+2)+'/'+(pauses.length+1)+').');
  await sleep(pauses[attempt]);
 }
}
