// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import {StableSum,StablePairedMoments} from '../packages/sheets/src/numerical-stability.ts';
const d=JSON.parse(await readFile(process.argv[2],'utf8'));
const expected=x=>typeof x==='string'?Number(x):x;
for(const [i,c]of d.sumCases.entries()){
 const s=new StableSum();for(const x of c.values)s.add(x);
 for(const [got,want]of [[s.value,expected(c.sum)],[s.mean(c.values.length),expected(c.mean)]]){
  // JSON does not reliably retain a signed zero; numeric equality is
  // intentional here. Unit tests separately verify underflow sign.
  assert.ok(got===want,'exact sum/mean case '+i+': '+got+' != '+want);
 }
}
for(const [i,c]of d.pairs.entries()){
 const p=new StablePairedMoments();for(let j=0;j<c.x.length;j++)p.add(c.x[j],c.y[j]);
 for(const [got,want]of [[p.x.variance(c.x.length-1),c.variance],[p.covariance(c.x.length-1),c.covariance],[p.slope,c.slope],[p.correlation(),c.correlation]]){
  assert.ok(Math.abs(got-want)<=Math.max(Number.MIN_VALUE,Math.abs(want)*3e-13),'paired oracle '+i+': '+got+' != '+want);
 }
}

