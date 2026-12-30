// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import {roundDecimal,decimalTextNumber} from '../packages/sheets/src/decimal-stability.ts';
import {parseFormulaTemporal} from '../packages/sheets/src/formula-temporal.ts';
import {findTextPosition} from '../packages/sheets/src/text-search.ts';
const data=JSON.parse(await readFile(process.argv[2],'utf8'));
const numeric=x=>typeof x==='string'?Number(x):x;
for(const [i,c]of data.rounds.entries()){
 for(const [j,mode]of ['nearest','up','down'].entries()){
  const got=roundDecimal(c.value,c.digits,mode),want=numeric(c.expected[j]);
  assert.ok(got===want,'decimal rounding '+i+' '+mode+': '+got+' != '+want);
 }
}
for(const [i,c]of data.conversions.entries()){
 const got=decimalTextNumber(c.text,c.shift),want=numeric(c.expected);
 assert.ok(got===want,'decimal conversion '+i+': '+got+' != '+want);
}
for(const [i,c]of data.dates.entries()){
 const got=parseFormulaTemporal(c.text,c.system);
 assert.equal(got.kind,'date','date '+i);assert.equal(got.day,c.day,'serial '+i);assert.equal(got.clock,c.clock,'clock '+i);
}
for(const [i,c]of data.searches.entries()){
 let steps=0;
 const got=findTextPosition(c.pattern,c.source,c.start,c.insensitive,c.wildcards,()=>{steps++;assert.ok(steps<=20000);});
 assert.equal(got,c.expected,'search '+i+' '+JSON.stringify(c));
}
