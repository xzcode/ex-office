// SPDX-License-Identifier: MIT
// Build-time only. The distributed application uses local, verified font bytes.
import { readFile, writeFile, rename, rm } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { resolve, dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { setTimeout as delay } from 'node:timers/promises';
const directory = resolve(dirname(fileURLToPath(import.meta.url)), '../assets/fonts');
const manifest = JSON.parse(await readFile(join(directory, 'manifest.json'), 'utf8'));
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const valid = (bytes, entry) => bytes.length === entry.bytes && sha(bytes) === entry.sha256;
const stageArg=process.argv.slice(2).find(arg=>arg.startsWith('--source-dir='));
const stage=stageArg?resolve(stageArg.slice('--source-dir='.length)):undefined;
if(stage&&!process.argv.includes('--offline'))throw new Error('Staged resources require offline verification');
if (manifest.version !== 1 || manifest.files.length !== 8 || manifest.notices.length !== 2) throw new Error('Unexpected font manifest');
for (const entry of [...manifest.files, ...manifest.notices]) {
  if (!/^[A-Za-z0-9_.-]+$/.test(entry.file) || !/^[0-9a-f]{64}$/.test(entry.sha256) || !Number.isSafeInteger(entry.bytes) || entry.bytes <= 0 || entry.bytes > 20_000_000 || !/^https:\/\/raw\.githubusercontent\.com\/notofonts\/noto-(?:fonts|cjk)\/[0-9a-f]{40}\/[A-Za-z0-9/_.-]+$/.test(entry.source)) throw new Error('Invalid pinned font entry');
  const target = join(directory, entry.file);
  const local = await readFile(target).catch(error => { if(error.code === 'ENOENT') return undefined; throw error; });
  const staged=stage?await readFile(join(stage,entry.file)):undefined;
  if(staged&&!valid(staged,entry))throw new Error(`Staged resource hash/size mismatch: ${entry.file}`);
  if (local) { if (!valid(local, entry)) throw new Error(`Unexpected existing resource: ${entry.file}; remove it and retry`); continue; }
  if(process.argv.includes('--offline')&&!staged)throw new Error(`Missing verified offline resource: ${entry.file}`);
  let bytes=staged;
  for (let attempt=1;!bytes&&attempt<=4;attempt++) {
    let response;
    try { response=await fetch(entry.source,{redirect:'error',signal:AbortSignal.timeout(120_000)}); }
    catch(error) {
      if(attempt===4)throw error;
      console.warn(`Font transport failure for ${entry.file}; retry ${attempt}/3`);
      await delay(1000*2**(attempt-1));continue;
    }
    if(!response.ok||!response.body){
      const status=response.status;await response.body?.cancel().catch(()=>{});
      if(attempt===4||!(status===408||status===429||status>=500&&status<=599))throw new Error(`Font resource unavailable: ${entry.file}: ${status}`);
      console.warn(`Font HTTP ${status} for ${entry.file}; retry ${attempt}/3`);
      await delay(1000*2**(attempt-1));continue;
    }
    const chunks=[];let length=0;
    try {
      for await(const chunk of response.body){length+=chunk.byteLength;if(length>entry.bytes)throw new Error(`Resource exceeds pinned size: ${entry.file}`);chunks.push(chunk);}
    } catch(error) {
      if(length>entry.bytes||attempt===4)throw error;
      console.warn(`Font stream interrupted for ${entry.file}; retry ${attempt}/3`);
      await delay(1000*2**(attempt-1));continue;
    }
    bytes=Buffer.concat(chunks);break;
  }
  if(!bytes)throw new Error(`Font resource unavailable: ${entry.file}`);
  if (!valid(bytes, entry)) throw new Error(`Resource hash mismatch: ${entry.file}`);
  const temporary = `${target}.${process.pid}.tmp`;
  try { await writeFile(temporary, bytes, { flag:'wx' }); await rename(temporary, target); } finally { await rm(temporary, { force:true }); }
  console.log(`Verified ${entry.file}`);
}
console.log('All eight offline font resources and both upstream licenses verified.');
