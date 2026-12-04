// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {assertProcessRelationship} from '../scripts/native-process-evidence.mjs';

test('Windows accepts only an actual native child of its own Playwright shell',()=>{
 const rows=[{ProcessId:1924,ParentProcessId:5788,Name:'EX Writer.exe',ExecutablePath:'C:\\test\\EX Writer.exe'},{ProcessId:5788,Name:'cmd.exe',ExecutablePath:'C:\\Windows\\System32\\cmd.exe'}];
 assert.equal(assertProcessRelationship('win32',1924,5788,rows),rows[0]);
 assert.equal(assertProcessRelationship('win32',1924,1924,rows),rows[0]);
 assert.throws(()=>assertProcessRelationship('win32',1924,9999,rows),/wrapper/);
 assert.throws(()=>assertProcessRelationship('win32',1924,5788,[{...rows[0],ParentProcessId:4321},rows[1]]),/does not belong/);
 assert.throws(()=>assertProcessRelationship('win32',1924,5788,[rows[0],{...rows[1],Name:'other.exe'}]),/wrapper/);
 assert.throws(()=>assertProcessRelationship('win32',1924,5788,[rows[1]]),/Missing live/);
 assert.throws(()=>assertProcessRelationship('win32',0,5788,rows),/Invalid process/);
 for(const platform of ['linux','darwin']){
  assert.doesNotThrow(()=>assertProcessRelationship(platform,1924,1924));
  assert.throws(()=>assertProcessRelationship(platform,1924,5788),/direct launcher/);
 }
});
