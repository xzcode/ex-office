// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {verifyDmg} from '../scripts/dmg-verify.mjs';
const busy={status:1,signal:null,stdout:'',stderr:'hdiutil: verify failed - Resource temporarily unavailable'};
const ok={status:0,signal:null,stdout:'verified',stderr:''};
test('DMG verification retries only a transient disk-image service error and still requires native success',async()=>{
 const calls=[],pauses=[],logs=[],results=[busy,busy,ok];
 await verifyDmg('test.dmg',{invoke:(program,args,options)=>{calls.push({program,args,options});return results.shift();},sleep:async ms=>{pauses.push(ms);},log:s=>logs.push(s)});
 assert.equal(calls.length,3);assert.deepEqual(pauses,[2000,4000]);assert.ok(calls.every(c=>c.program==='hdiutil'&&c.args[0]==='verify'&&c.args[1]==='test.dmg'&&c.options.timeout===120000));
 assert.ok(logs.includes('verified'));
});
test('DMG verification never accepts exhaustion or a hard image-integrity failure',async()=>{
 let calls=0;const delays=[];await assert.rejects(verifyDmg('test.dmg',{invoke:()=>{calls++;return busy;},sleep:async ms=>{delays.push(ms);},log:()=>{}}),/DMG verification failed/);
 assert.equal(calls,4);assert.deepEqual(delays,[2000,4000,8000]);
 calls=0;await assert.rejects(verifyDmg('test.dmg',{invoke:()=>{calls++;return {status:1,signal:null,stderr:'hdiutil: verify failed - checksum mismatch'};},sleep:async()=>{throw Error('Unexpected retry');},log:()=>{}}),/checksum mismatch/);assert.equal(calls,1);
});
test('DMG verification propagates native launch errors and signals without retries',async()=>{
 const failure=Error('ETIMEDOUT');const opts={sleep:async()=>{throw Error('Unexpected retry');},log:()=>{}};
 await assert.rejects(verifyDmg('test.dmg',{...opts,invoke:()=>({status:null,signal:'SIGTERM',error:failure})}),e=>e===failure);
 await assert.rejects(verifyDmg('test.dmg',{...opts,invoke:()=>({status:null,signal:'SIGTERM',stderr:busy.stderr})}),/DMG verification failed/);
});
