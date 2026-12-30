// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import {loanPayment,presentValue,futureValue,solveCashflowRate,solveAnnuityRate} from '../packages/sheets/src/financial-stability.ts';
const d=JSON.parse(await readFile(process.argv[2],'utf8'));
const tick=()=>{};
const near=(actual,expected,relative,absolute,label)=>assert.ok(Number.isFinite(actual)&&Math.abs(actual-expected)<=Math.max(absolute,Math.abs(expected)*relative),label+': '+actual+' != '+expected);
for(const [i,c]of d.loans.entries()){
 near(loanPayment(c.rate,c.n,c.pv,c.fv,c.type),c.payment,2e-11,1e-10,'PMT '+i);
 near(presentValue(c.rate,c.n,c.pmt,c.fv,c.type),c.present,2e-11,1e-10,'PV '+i);
 near(futureValue(c.rate,c.n,c.pmt,c.pv,c.type),c.future,2e-11,1e-10,'FV '+i);
}
for(const [i,c]of d.roots.entries())
 near(solveCashflowRate(c.flows,c.times,c.guess,tick),c.expected,2e-10,4e-15,'cash-flow root '+i);
for(const [i,c]of d.annuities.entries())
 near(solveAnnuityRate(c.n,c.pmt,c.pv,c.fv,c.type,c.guess,tick),c.expected,2e-10,4e-15,'RATE '+i);

