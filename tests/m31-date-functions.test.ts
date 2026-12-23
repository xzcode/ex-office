// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import type {CellValue} from '@office-ex/core';
import {DATE_FUNCTIONS,evaluateDateFunction} from '../packages/sheets/src/date-functions.js';

// This suite checks published rules/observations, not a locally run Excel oracle.
// Microsoft sources: https://support.microsoft.com/en-us/excel/functions/{date,
// time,days,weekday,edate,eomonth}-function and MS-XLS 2.5.65 DateAsNum.
// Published original Excel-build observations supplement underspecified serial
// zero, phantom month-end and binary64 half-second cases:
// https://handbook.dnacalc.com/functions/DAY.html
// https://handbook.dnacalc.com/functions/SECOND.html
// https://handbook.dnacalc.com/functions/HOUR.html
// No third-party calculation implementation or dependency is used.

type Scalar=Exclude<CellValue,{kind:'formula'}>;
const n=(value:number):Scalar=>({kind:'number',value});
const s=(value:string):Scalar=>({kind:'string',value});
const b=(value:boolean):Scalar=>({kind:'boolean',value});
const blank:Scalar={kind:'blank'};
const err=(value:Extract<Scalar,{kind:'error'}>['value']):Scalar=>({kind:'error',value});
const run=(name:string,args:readonly Scalar[],system:'1900'|'1904'='1900')=>evaluateDateFunction(name,args,system);
function value(name:string,args:number[],expected:number,system:'1900'|'1904'='1900'){
  assert.deepEqual(run(name,args.map(n),system),n(expected),`${name}(${args}) [${system}]`);
}

// Examples in Microsoft's DATE help and exact date-system boundaries.
test('M31 DATE normalizes month/day overflow and preserves 1900 phantom dates',()=>{
  for(const [args,expected] of [
    [[1900,1,1],1],[[1900,2,28],59],[[1900,2,29],60],[[1900,3,1],61],
    [[1900,1,60],60],[[1900,3,0],60],[[1900,1,0],0],[[1900,2,30],61],
    [[2008,1,1],39448],[[108,1,2],39449],[[2008,14,2],39846],
    [[2008,-3,2],39327],[[2008,1,35],39482],[[2008,1,-15],39432],
    [[2024,2,29],45351],[[2100,2,29],73110],[[9999,12,31],2958465],
    [[9999,13,-1],2958464],[[2008.9,1.9,2.9],39449]
  ] as [number[],number][])value('DATE',args,expected);
});

test('M31 1904 date system has its own origin, leap years and upper bound',()=>{
  value('DATE',[1904,1,1],0,'1904');value('DATE',[4,1,1],0,'1904');
  value('DATE',[1904,2,29],59,'1904');value('DATE',[2008,1,1],37986,'1904');
  value('DATE',[9999,12,31],2957003,'1904');
  assert.deepEqual(run('DATE',[n(1903),n(12),n(31)],'1904'),err('#NUM!'));
});

test('M31 DATE rejects invalid years, nonfinite and out-of-range results',()=>{
  for(const args of [[-1,1,1],[10000,1,1],[1900,1,-1],[9999,12,32],[2024,1e100,1],[2024,1,1e100],[Infinity,1,1]]){
    assert.deepEqual(run('DATE',args.map(n)),err('#NUM!'));
  }
});

test('M31 numeric and empty-cell coercion is typed; errors propagate',()=>{
  assert.deepEqual(run('DATE',[s(' 2024 '),s('2'),s('29')]),n(45351));
  assert.deepEqual(run('DATE',[blank,b(true),b(true)]),n(1));
  assert.deepEqual(run('TIME',[blank,b(true),s('3e1')]),n(90/86400));
  assert.deepEqual(run('YEAR',[s('60')]),n(1900));
  assert.deepEqual(run('DATE',[s(''),n(1),n(1)]),err('#VALUE!'));
  assert.deepEqual(run('DATE',[s('2024-01-01'),n(1),n(1)]),err('#VALUE!'));
  assert.deepEqual(run('DAY',[err('#REF!')]),err('#REF!'));
  assert.deepEqual(run('DATE',[n(2024),err('#N/A'),n(1)]),err('#N/A'));
});

test('M31 date components handle serial zero, fake leap day and fractional days',()=>{
  for(const [serial,year,month,day] of [[0,1900,1,0],[0.999999,1900,1,0],[1,1900,1,1],[59.99,1900,2,28],[60.99,1900,2,29],[61,1900,3,1],[2958465.99,9999,12,31]]){
    value('YEAR',[serial],year);value('MONTH',[serial],month);value('DAY',[serial],day);
  }
  value('YEAR',[0],1904,'1904');value('MONTH',[0],1,'1904');value('DAY',[0],1,'1904');
  value('DAY',[59],29,'1904');value('MONTH',[60],3,'1904');
});

test('M31 TIME normalizes clock overflow and truncates fractional components',()=>{
  value('TIME',[12,0,0],0.5);value('TIME',[27,0,0],0.125);
  value('TIME',[0,750,0],45000/86400);value('TIME',[0,0,2000],2000/86400);
  value('TIME',[23,59,59],86399/86400);value('TIME',[24,0,0],0);
  value('TIME',[1,-30,0],1800/86400);value('TIME',[0,1,-30],30/86400);
  value('TIME',[12.9,0.9,0.9],0.5);
  for(const args of [[-1,0,0],[0,0,-1],[32768,0,0],[0,32768,0],[0,0,32768]])assert.deepEqual(run('TIME',args.map(n)),err('#NUM!'));
});

test('M31 clock components round at seconds and wrap midnight without changing the date',()=>{
  const serial=(12*3600+34*60+56)/86400;
  value('HOUR',[serial],12);value('MINUTE',[serial],34);value('SECOND',[serial],56);
  value('HOUR',[45351+serial],12);value('MINUTE',[45351+serial],34);value('SECOND',[45351+serial],56);
  value('SECOND',[39.32/86400],39);value('SECOND',[39.76/86400],40);
  value('MINUTE',[59.75/86400],1);value('HOUR',[3599.75/86400],1);
  for(const name of ['HOUR','MINUTE','SECOND'])value(name,[0.999999],0);
  value('DAY',[0.999999],0);
  // Recorded Excel binary64 boundary: do not replace staged extraction with
  // Math.round(serial * 86400), which can change this result.
  value('SECOND',[0.5+1/86400*1.5],1);
});

test('M31 WEEKDAY supports every documented return type and historical offset',()=>{
  value('WEEKDAY',[1],1);value('WEEKDAY',[60,2],3);value('WEEKDAY',[61,2],4);
  value('WEEKDAY',[0],7);value('WEEKDAY',[0],6,'1904');
  const thursday=39492;
  for(const [type,expected] of [[1,5],[2,4],[3,3],[11,4],[12,3],[13,2],[14,1],[15,7],[16,6],[17,5]])value('WEEKDAY',[thursday,type],expected);
  for(const type of [0,4,10,18,-1])assert.deepEqual(run('WEEKDAY',[n(thursday),n(type)]),err('#NUM!'));
});

test('M31 DAYS retains fractional numeric differences and includes the fictitious leap day',()=>{
  value('DAYS',[61,59],2);value('DAYS',[2.75,1.25],1.5);value('DAYS',[1.25,2.75],-1.5);
  value('DAYS',[60,0],60,'1904');
  assert.deepEqual(run('DAYS',[n(-1),n(1)]),err('#NUM!'));
  assert.deepEqual(run('DAYS',[n(2),n(2958466)]),err('#NUM!'));
});

test('M31 month arithmetic clamps Gregorian month ends and truncates month offsets',()=>{
  value('EDATE',[45322,1],45351); // 2024-01-31 -> 2024-02-29
  value('EDATE',[45351,12],45716); // 2024-02-29 -> 2025-02-28
  value('EDATE',[45382,-1.9],45351); // 2024-03-31 -> 2024-02-29
  value('EDATE',[45322.75,1.9],45351);
  value('EOMONTH',[40544,1],40602); // Microsoft 2011-01-01 example
  value('EOMONTH',[40544,-3],40482);
  value('EOMONTH',[60,0],59);value('EDATE',[60,12],425);
  value('EOMONTH',[45322,0],45322);value('EOMONTH',[0,1],59,'1904');
  assert.deepEqual(run('EDATE',[n(2958465),n(1)]),err('#NUM!'));
  assert.deepEqual(run('EOMONTH',[n(0),n(-1)]),err('#NUM!'));
});

test('M31 date-text parsing remains explicitly unsupported without a calculation locale',()=>{
  for(const name of ['YEAR','MONTH','DAY','HOUR','MINUTE','SECOND','WEEKDAY'])assert.deepEqual(run(name,[s('03/04/2024')]),{kind:'unsupported'});
  for(const name of ['EDATE','EOMONTH'])assert.deepEqual(run(name,[s('01/02/2024'),n(1)]),{kind:'unsupported'});
  assert.deepEqual(run('DAYS',[s('60'),n(1)]),{kind:'unsupported'});
  assert.deepEqual(run('DAYS',[s('1-MAR-2024'),s('29-FEB-2024')]),{kind:'unsupported'});
  assert.deepEqual(run('HOUR',[s('12:30 PM')]),{kind:'unsupported'});
});

test('M31 date functions validate arity and the date-base range; unknown dispatch stays open',()=>{
  assert.equal(DATE_FUNCTIONS.length,12);assert.equal(run('TODAY',[]),undefined);
  for(const name of DATE_FUNCTIONS)assert.deepEqual(run(name,[]),err('#VALUE!'));
  for(const name of ['YEAR','MONTH','DAY','HOUR','MINUTE','SECOND','WEEKDAY']){
    assert.deepEqual(run(name,[n(-0.01)]),err('#NUM!'));
    assert.deepEqual(run(name,[n(2958466)]),err('#NUM!'));
    assert.deepEqual(run(name,[n(2957004)],'1904'),err('#NUM!'));
  }
  assert.deepEqual(run('DATE',[n(2024),n(1),n(1),n(0)]),err('#VALUE!'));
  assert.deepEqual(run('day',[n(60)]),n(29));
});
