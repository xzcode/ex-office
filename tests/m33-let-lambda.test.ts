// SPDX-License-Identifier: MIT
// Original implementation regressions based on Microsoft function contracts:
// https://support.microsoft.com/en-us/excel/functions/let-function
// https://support.microsoft.com/en-us/excel/functions/lambda-function
import test from 'node:test';
import assert from 'node:assert/strict';
import {OfficeError} from '@office-ex/contracts';
import type {CellValue} from '@office-ex/core';
import {WorkbookCalculator,type CalculationWorkbook} from '../packages/sheets/src/calculation.js';
import {parseFormula,serializeFormula,formulaIsSupported} from '../packages/sheets/src/formula.js';
const error=(value:Extract<CellValue,{kind:'error'}>['value']):CellValue=>({kind:'error',value});
const number=(value:number):CellValue=>({kind:'number',value});
function calculate(source:string){
 const doc:CalculationWorkbook={kind:'sheets',documentId:'lexical',sheets:[{id:'s',name:'Sheet 1',cells:{'1:1':{value:{kind:'formula',source}}}}]};
 return new WorkbookCalculator().calculate(doc).get('s',1,1);
}
test('M33 LET binds expressions once in lexical order and honors nested scopes',()=>{
 for(const [source,value] of [
  ['=LET(x,5,SUM(x,1))',6],['=LET(x,3,y,x*2,x+y)',9],
  ['=LET(x,2,LET(x,3,x)+x)',5],['=LET(x,2,x,x+1,x)',3],
  ['=LET(first,3,second,first*2,second+second)',12],['=LET(unused,1/0,7)',7],
  ['=LET(名,3,名+2)',5]
 ] as const)assert.deepEqual(calculate(source).value,number(value),source);
 assert.equal(calculate('=LET(x,FUTUREFUNCTION(1),x)').state,'unsupported');
 assert.equal(calculate('=LET(x,2,unknown+x)').state,'unsupported');
 assert.equal(calculate('=x').state,'unsupported');
});
test('M33 LET/lambda bindings validate declarations and preserve exact source roundtrips',()=>{
 for(const source of ['=LET(A1,2,A1)','=LET(c,2,c)','=LET(RC,2,RC)','=LET(R1C,2,R1C)','=LET(RC1,2,RC1)','=LET(x,1)','=LET(x,1,x,2)','=LAMBDA(a.b,a.b)(1)','=LAMBDA(x,x,x)(1,2)'])assert.deepEqual(calculate(source).value,error('#VALUE!'),source);
 assert.deepEqual(calculate('=LET(XFE1,2,XFE1+1)').value,number(3));
 const source='=LET(tax,0.2,price,LAMBDA(amount,amount*(1+tax)),price(100))';
 assert.deepEqual(parseFormula(serializeFormula(parseFormula(source))),parseFormula(source));
 assert.equal(formulaIsSupported(parseFormula(source)),true);
 assert.equal(formulaIsSupported(parseFormula('=LET(x,2,FUTUREFUNCTION(x))')),false);
 assert.equal(formulaIsSupported(parseFormula('=LAMBDA(x,missing+x)(2)')),false);
 assert.equal(formulaIsSupported(parseFormula('=outside')),false);
});
test('M33 immediately called and locally bound LAMBDA functions retain captured environments',()=>{
 for(const [source,value] of [
  ['=LAMBDA(number,number+1)(1)',2],['=LAMBDA(42)()',42],
  ['=LET(double,LAMBDA(x,x*2),double(5))',10],
  ['=LET(tax,0.2,price,LAMBDA(amount,amount*(1+tax)),price(100))',120],
  ['=LET(x,2,f,LAMBDA(n,n+x),LET(x,100,f(3)))',5],
  ['=LAMBDA(x,LAMBDA(y,x+y))(3)(4)',7],
  ['=LET(apply,LAMBDA(f,x,f(x)),apply(LAMBDA(n,n*n),4))',16],
  ['=_xlfn.LAMBDA(_xlpm.number,_xlpm.number+1)(2)',3],
  ['=_xlfn.LET(_xlpm.x,2,_xlpm.x+1)',3]
 ] as const)assert.deepEqual(calculate(source).value,number(value),source);
 for(const source of ['=LAMBDA(x,x+1)(1,2)','=LAMBDA(x,x+1)()','=LET(f,1,f(2))'])assert.deepEqual(calculate(source).value,error('#VALUE!'),source);
 assert.deepEqual(calculate('=LAMBDA(x,x+1)').value,error('#CALC!'));
 assert.equal(calculate('=LET(f,LAMBDA(n,FUTUREFUNCTION(n)),f(3))').state,'unsupported');
 const shadow='=LET(FILTER,LAMBDA(x,x+100),_xlfn._xlws.FILTER({1;2},{FALSE;TRUE}))';
 assert.deepEqual(calculate(shadow).array?.values,[number(2)]);
 assert.deepEqual(calculate(serializeFormula(parseFormula(shadow))).array?.values,[number(2)]);
 assert.deepEqual(calculate('=LET(FILTER,LAMBDA(x,x+100),FILTER(1))').value,number(101));
});
test('M33 arrays flow through LET and lambda arguments, closures and aggregations',()=>{
 const a=calculate('=LET(data,SEQUENCE(4),FILTER(data,data>2))');assert.deepEqual(a.array?.values,[number(3),number(4)]);
 const b=calculate('=LET(scale,LAMBDA(data,factor,data*factor),scale(SEQUENCE(2,2),3))');assert.deepEqual(b.array?.values,[number(3),number(6),number(9),number(12)]);
 assert.deepEqual(calculate('=LET(data,SEQUENCE(3),SUM(data)+SUM(data))').value,number(12));
 assert.deepEqual(calculate('=LAMBDA(data,SUM(data))({1,2;3,4})').value,number(10));
 assert.equal(calculate('=IFERROR(LET(data,FUTUREFUNCTION(1),SUM(data)),0)').state,'unsupported');
});
test('M33 explicit higher-order recursion remains bounded without runtime code evaluation',()=>{
 assert.deepEqual(calculate('=LET(f,LAMBDA(self,n,IF(n=0,1,n*self(self,n-1))),f(f,5))').value,number(120));
 assert.throws(()=>calculate('=LET(f,LAMBDA(self,n,self(self,n+1)),f(f,0))'),(e:unknown)=>e instanceof OfficeError&&e.code==='limit');
 // A global named-function registry is deliberately not fabricated.
 assert.equal(calculate('=UNKNOWNNAMEDLAMBDA(1)').state,'unsupported');
});
