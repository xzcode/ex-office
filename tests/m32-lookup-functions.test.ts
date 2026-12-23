// SPDX-License-Identifier: MIT
/** Evidence levels, deliberately kept separate:
 * 1. Microsoft-documented modes/examples:
 * https://support.microsoft.com/en-us/excel/functions/xlookup-function
 * https://support.microsoft.com/en-us/excel/functions/xmatch-function
 * 2. Author-published ORIGINAL Excel observations, not a third-party engine:
 * https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/lookup.golden.json
 * Retrieved blob 59751560c12a19a235d723925838a3a838d5971d; Excel Mac 16.115,
 * ja-JP, captured 2026-11-18T04:26:02Z (blank and error-key observations).
 * https://github.com/DnaCalc/DnaCalc/blob/95eb0cb2efcfb6a25b0e38b8764829f48f67430f/crates/calc-func/tests/captures/catalogue/sections/dczsn1_collation.capture.json
 * https://github.com/DnaCalc/DnaCalc/blob/95eb0cb2efcfb6a25b0e38b8764829f48f67430f/crates/calc-func/tests/captures/catalogue/sections/fn1_collation.capture.json
 * Excel Windows 16.0.20527.20088, en-ZA, author-recorded Unicode/UTF-16 probes.
 * 3. Our contract/invariant tests cover lazy access, budgets and conservative
 * boundaries. Those tests are not described as local Microsoft Excel runs.
 * No third-party formula implementation or runtime is imported here.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import {lookupMatch,type LookupScalar,type LookupVector,type LookupUnsupported} from '../packages/sheets/src/lookup-functions.js';

const n=(value:number):LookupScalar=>({kind:'number',value});
const s=(value:string):LookupScalar=>({kind:'string',value});
const b=(value:boolean):LookupScalar=>({kind:'boolean',value});
const e=(value:Extract<LookupScalar,{kind:'error'}>['value']):LookupScalar=>({kind:'error',value});
const blank:LookupScalar={kind:'blank'},missing={kind:'missing'} as const,unsupported:LookupUnsupported={kind:'unsupported'};
const found=(index:number)=>({kind:'match',index});
const absent={kind:'not-found'} as const;
const vector=(values:readonly (LookupScalar|LookupUnsupported)[]):LookupVector=>({length:values.length,get:index=>values[index]!});
const match=(value:LookupScalar|{kind:'missing'},values:readonly (LookupScalar|LookupUnsupported)[],mode=0,direction=1)=>lookupMatch(value,vector(values),mode,direction);

test('M32 Microsoft examples: exact, next larger, text and reverse positions',()=>{
  const numbers=[5,4,3,2,1].map(n);
  assert.deepEqual(match(n(4),numbers),found(1));
  assert.deepEqual(match(n(4.5),numbers,1),found(0));
  assert.deepEqual(match(s('Gra'),['Apple','Grape','Pear'].map(s),1),found(1));
  assert.deepEqual(match(s('pear'),['Pear','Grape','PEAR'].map(s),0,-1),found(2));
  assert.deepEqual(match(n(7),numbers),absent);
});

test('M32 captured Excel: blank references, omitted values, zero and empty text stay distinct',()=>{
  const values=[blank,s(''),n(0),s('0'),b(false),b(true),n(7)];
  assert.deepEqual(match(blank,values),found(0));
  assert.deepEqual(match(missing,values),found(0));
  assert.deepEqual(match(s(''),values),found(1));
  assert.deepEqual(match(n(0),values),found(2));
  assert.deepEqual(match(s('0'),values),found(3));
  assert.deepEqual(match(b(false),values),found(4));
  assert.deepEqual(match(b(true),values),found(5));
  // lookup.golden xlookup_blank_value_skips_zero_key / zero_skips_blank_key.
  assert.deepEqual(match(blank,[n(0),n(7),s('x')]),absent);
  assert.deepEqual(match(n(0),[blank,n(7),s('x')]),absent);
  assert.deepEqual(match(s(''),[blank,n(0)]),absent);
});

test('M32 captured Excel: approximate blank and mixed type keys use type ordering',()=>{
  // lookup.golden xlookup_smaller_blank_value_takes_largest and related cases.
  assert.deepEqual(match(blank,[s(''),n(7),s('x')],-1),found(2));
  assert.deepEqual(match(blank,[n(0),n(7),s('x')],1),absent);
  assert.deepEqual(match(n(0),[blank,n(7),s('x')],1),found(1));
  assert.deepEqual(match(blank,[b(true)],-1),found(0));
  assert.deepEqual(match(blank,[e('#N/A')],-1),found(0));
  assert.deepEqual(match(b(true),[blank],1),found(0));
  // Cross-type ordering is numbers < text < logicals < errors < blanks.
  assert.deepEqual(match(s('z'),[n(100),s('x'),b(false),b(true)],1),found(2));
  assert.deepEqual(match(b(false),[s('z'),n(100)],-1),found(0));
  assert.deepEqual(match(n(7),[s('0'),n(6)],1),found(0));
});

test('M32 captured Excel: lookup-array errors are keys; lookup-value errors propagate',()=>{
  // xlookup_error_in_lookup_array finds 30 after the NA cell.
  assert.deepEqual(match(n(30),[n(10),e('#N/A'),n(30)]),found(2));
  assert.deepEqual(match(n(30),[e('#N/A'),e('#DIV/0!')]),absent);
  const errors=[n(10),e('#VALUE!'),n(30),e('#DIV/0!'),n(50),e('#N/A'),n(60),n(70)];
  // err_cells_err1_xmatch_80_m1 and err_cells_err1_xmatch_95_m1.
  assert.deepEqual(match(n(80),errors,1),found(3));
  assert.deepEqual(match(n(95),errors,1),found(3));
  assert.deepEqual(match(n(10),errors,1),found(0));
  assert.deepEqual(match(e('#REF!'),errors),e('#REF!'));
  assert.notDeepEqual(match(e('#N/A'),errors),absent);
});

test('M32 captured Excel: error keys have their standard Excel order',()=>{
  const errors=['#N/A','#NUM!','#NAME?','#REF!','#VALUE!','#DIV/0!','#NULL!'] as const;
  // err_cells_err2_xmatch_80_m1 chooses the #NULL! position, not the first error.
  assert.deepEqual(match(n(80),[...errors.map(e),n(10)],1),found(6));
  assert.deepEqual(match(n(80),[...errors.map(e),n(10)],1,-1),found(6));
  assert.deepEqual(match(blank,errors.map(e),-1),found(0));
  // Relative ordering among newer error types remains unverified.
  assert.deepEqual(match(n(1),[e('#SPILL!'),e('#CALC!')],1),unsupported);
  assert.deepEqual(match(n(1),[e('#SPILL!'),e('#CALC!')]),absent);
});

test('M32 linear duplicates and nearest values honor the requested direction',()=>{
  // Captured omitted-mode/reverse-mode cases use {20;20;30}.
  assert.deepEqual(match(n(20),[n(20),n(20),n(30)]),found(0));
  assert.deepEqual(match(n(20),[n(20),n(20),n(30)],0,-1),found(1));
  const values=[n(20),n(30),n(20),n(10),n(30)];
  assert.deepEqual(match(n(25),values,-1),found(0));
  assert.deepEqual(match(n(25),values,-1,-1),found(2));
  assert.deepEqual(match(n(25),values,1),found(1));
  assert.deepEqual(match(n(25),values,1,-1),found(4));
});

test('M32 binary ascending/descending exact and neighboring keys use the supplied sorted order',()=>{
  // Captured xmatch_binary_search_ascending is XMATCH(30,{10;20;30;40},0,2)=3.
  assert.deepEqual(match(n(30),[10,20,30,40].map(n),0,2),found(2));
  for(const direction of [2,-2]){
    const values=(direction===2?[10,20,30,40]:[40,30,20,10]).map(n);
    for(let i=0;i<values.length;i++)assert.deepEqual(match(values[i]!,values,0,direction),found(i));
    assert.deepEqual(match(n(25),values,-1,direction),found(direction===2?1:2));
    assert.deepEqual(match(n(25),values,1,direction),found(direction===2?2:1));
    assert.deepEqual(match(n(5),values,-1,direction),absent);
    assert.deepEqual(match(n(45),values,1,direction),absent);
    assert.deepEqual(match(n(25),values,0,direction),absent);
    assert.deepEqual(match(n(5),values,1,direction),found(direction===2?0:3));
    assert.deepEqual(match(n(45),values,-1,direction),found(direction===2?3:0));
  }
});

test('M32 observed binary duplicate example selects the third row',()=>{
  // Michael Girvin's original Excel example, PDF p17 (not a local Excel run):
  // https://people.highline.edu/mgirvin/AllClasses/218M365/Content/ExcelBasics06.pdf
  // XLOOKUP(2,{1;1;2;2;3;3},{4;6;10;5;16;22},,-1,2) returns 10.
  assert.deepEqual(match(n(2),[1,1,2,2,3,3].map(n),-1,2),found(2));
  // Contract: binary search does not promise the first/last duplicate. This
  // all-equal stress case checks bounded probing, not an Excel tie oracle.
  let reads=0;
  const result=lookupMatch(n(2),{length:1_000_000,get:()=>{reads++;return n(2);}},0,2);
  assert.equal(result.kind,'match');
  assert.equal(reads,1);
});

test('M32 binary mixed types and blanks do not coerce the lookup key',()=>{
  const ascending=[n(-1),n(0),n(1),s('0'),s('a'),b(false),b(true),e('#N/A'),blank];
  for(const direction of [2,-2]){
    const values=direction===2?ascending:[...ascending].reverse();
    for(const value of [n(0),s('0'),b(false),blank]){
      const index=values.findIndex(v=>JSON.stringify(v)===JSON.stringify(value));
      assert.deepEqual(match(value,values,0,direction),found(index));
    }
    assert.deepEqual(match(s('z'),values,1,direction),found(direction===2?5:3));
    assert.deepEqual(match(n(0.5),values,-1,direction),found(direction===2?1:7));
  }
});

test('M32 exact numeric matching does not borrow arithmetic comparison tolerances',()=>{
  assert.deepEqual(match(n(0.1+0.2),[n(0.3)]),absent);
  assert.deepEqual(match(n(1+Number.EPSILON),[n(1)],0,2),absent);
  assert.deepEqual(match(n(-0),[n(0)]),found(0));
  assert.deepEqual(match(n(0.1+0.2),[n(0.3)],-1),found(0));
});

test('M32 explicit wildcards are literal by default and honor tilde escapes',()=>{
  const values=[s('ab'),s('a*b'),s('a?b'),s('a~b'),s('a[b]'),s(''),n(123),blank];
  assert.deepEqual(match(s('a*b'),values),found(1));
  assert.deepEqual(match(s('a*b'),values,2),found(0));
  assert.deepEqual(match(s('a~*b'),values,2),found(1));
  assert.deepEqual(match(s('a~?b'),values,2),found(2));
  assert.deepEqual(match(s('a~~b'),values,2),found(3));
  assert.deepEqual(match(s('a[b]'),values,2),found(4));
  assert.deepEqual(match(s('*'),values,2,-1),found(5));
  assert.deepEqual(match(s('1*'),[n(123),s('123')],2),found(1));
  assert.deepEqual(match(s('~'),[s('~')],2),found(0));
});

test('M32 captured Windows Excel: wildcard question marks consume UTF-16 units',()=>{
  // fn1_collation rows 218,220,222,224.
  assert.deepEqual(match(s('??'),[s('😀'),s('a'),s('ab')],2),found(0));
  assert.deepEqual(match(s('?'),[s('😀'),s('a'),s('ab')],2),found(1));
  assert.deepEqual(match(s('Σ*'),[s('ς'),s('σ'),s('Σ')],2),found(0));
  assert.deepEqual(match(s('i*'),[s('İ'),s('i'),s('ı')],2),found(1));
});

test('M32 captured Windows Excel: canonical text, case, ligature and soft-hyphen lookup folds',()=>{
  // dczsn1_collation rows 118-126; strings are never changed in source cells.
  assert.deepEqual(match(s('e\u0301'),[s('é')]),found(0));
  assert.deepEqual(match(s('SS'),[s('ß')]),found(0));
  assert.deepEqual(match(s('ae'),[s('æ')]),found(0));
  assert.deepEqual(match(s('Α'),[s('α')]),found(0));
  assert.deepEqual(match(s('б'),[s('Б')]),found(0));
  assert.deepEqual(match(s('a\u00adb'),[s('a-b'),s('ab')]),found(1));
  assert.deepEqual(match(s('あ'),[s('ア'),s('Ａ'),s('A')]),absent);
  assert.deepEqual(match(s('A'),[s('Ａ'),s('A')]),found(1));
  // dczsn1_collation rows 131-133.
  assert.deepEqual(match(s('β'),['a','b','α','γ'].map(s),-1),found(2));
  assert.deepEqual(match(s('β'),['a','b','α','γ'].map(s),1),found(3));
  // A binary exact match can avoid any unverified cross-script comparison.
  assert.deepEqual(match(s('e\u0301'),[s('a'),s('é'),s('z')],0,2),found(1));
});

test('M32 unverified text ordering and regex stay unsupported instead of inventing caches',()=>{
  assert.deepEqual(match(s('乙'),[s('甲'),s('丙')],1),unsupported);
  assert.deepEqual(match(s('a-b'),[s('ab'),s('ac')],-1),unsupported);
  assert.deepEqual(match(s('a.*'),[s('abc')],3),unsupported);
  assert.deepEqual(match(s('乙'),[s('甲'),s('乙')]),found(1));
  assert.deepEqual(match(s('乙'),[s('甲'),s('乙')],1),found(1));
  assert.deepEqual(match(s('乙'),[s('乙'),s('甲')],-1,-1),found(0));
});

test('M32 sparse whole-column linear lookup preserves blank-gap positions and lazy values',()=>{
  const reads:number[]=[];
  const cells=new Map<number,LookupScalar|LookupUnsupported>([[10,n(7)],[1_048_575,n(9)]]);
  const sparse:LookupVector={length:1_048_576,get(index){reads.push(index);return cells.get(index)??blank;},
    *indices(direction){yield* direction===1?[10,1_048_575]:[1_048_575,10];}};
  assert.deepEqual(lookupMatch(blank,sparse),found(0));
  assert.deepEqual(reads,[]);
  assert.deepEqual(lookupMatch(blank,sparse,0,-1),found(1_048_574));
  assert.deepEqual(reads,[1_048_575]);
  reads.length=0;
  let ticks=0;
  assert.deepEqual(lookupMatch(n(9),sparse,0,1,()=>{ticks++;}),found(1_048_575));
  assert.deepEqual(reads,[10,1_048_575]);
  assert.ok(ticks<20);
  reads.length=0;
  assert.deepEqual(lookupMatch(n(0),sparse),absent);
  assert.deepEqual(reads,[10,1_048_575]);
});

test('M32 an implicit blank hit does not force the next stored dependency',()=>{
  let reads=0;
  const sparse:LookupVector={length:100,get(){reads++;return unsupported;},*indices(){yield 50;}};
  assert.deepEqual(lookupMatch(blank,sparse),found(0));
  assert.equal(reads,0);
  assert.deepEqual(lookupMatch(n(0),sparse),unsupported);
  assert.equal(reads,1);
  const entries:LookupVector={length:100,get(){throw new Error('adapter is sparse');},*entries(){yield {index:50,get value(){reads++;return unsupported;}};}};
  assert.deepEqual(lookupMatch(blank,entries),found(0));
  assert.equal(reads,1);
});

test('M32 matched values stop before later unsupported dependencies in either direction',()=>{
  const values=[n(1),unsupported,n(2)];
  assert.deepEqual(match(n(1),values),found(0));
  assert.deepEqual(match(n(2),values,0,-1),found(2));
  assert.deepEqual(match(n(2),values),unsupported);
  assert.deepEqual(match(n(1),values,0,-1),unsupported);
});

test('M32 binary access is logarithmic and all work remains cancellable',()=>{
  let reads=0,ticks=0;
  const values:LookupVector={length:1_048_576,get(index){reads++;return n(index*2);}};
  assert.deepEqual(lookupMatch(n(1_900_001),values,1,2,()=>{ticks++;}),found(950_001));
  assert.ok(reads<=21);
  assert.ok(ticks<=45);
  let budget=0;
  assert.throws(()=>lookupMatch(n(-1),values,0,1,()=>{if(++budget>16)throw new Error('budget');}),/budget/);
  budget=0;
  assert.throws(()=>lookupMatch(s('*z'),vector([s('a'.repeat(100))]),2,1,()=>{if(++budget>16)throw new Error('budget');}),/budget/);
});

test('M32 invalid modes and sparse coordinates have explicit safe results',()=>{
  for(const mode of [-2,0.5,4,NaN,Infinity])assert.deepEqual(match(n(1),[n(1)],mode),e('#VALUE!'));
  for(const direction of [-3,0,0.5,3,NaN])assert.deepEqual(match(n(1),[n(1)],0,direction),e('#VALUE!'));
  // Original reporter observed #VALUE! for wildcard+binary on sorted input:
  // https://techcommunity.microsoft.com/discussions/excelgeneral/xlookup-with-binary-search/1054782
  assert.deepEqual(match(s('*1*'),[s('1'),s('2')],2,2),e('#VALUE!'));
  assert.deepEqual(match(s('*1*'),[s('2'),s('1')],2,-2),e('#VALUE!'));
  assert.deepEqual(match(n(1),[]),absent);
  assert.deepEqual(lookupMatch(n(1),{length:-1,get:()=>n(1)}),e('#VALUE!'));
  assert.deepEqual(lookupMatch(n(9),{length:10,get:()=>n(1),*indices(){yield 3;yield 2;}}),unsupported);
  assert.deepEqual(lookupMatch(n(9),{length:10,get:()=>n(1),*indices(){yield 10;}}),unsupported);
  assert.deepEqual(match(n(Infinity),[n(1)]),unsupported);
});
