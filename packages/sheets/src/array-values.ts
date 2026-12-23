/** Original bounded rectangular-array primitives. These values are derived
 * calculation state; they never become source cells or undo commands. */
import { assert } from '@office-ex/contracts';
import type { CellValue } from '@office-ex/core';

export type ArrayScalar=Exclude<CellValue,{kind:'formula'}>;
export interface CalculationArray {
  readonly rows:number;
  readonly columns:number;
  /** Row-major order. Internal blanks retain reference semantics until a
   * value crosses the formula-cell boundary. */
  readonly values:readonly ArrayScalar[];
}
export interface ArrayValue {readonly kind:'array-value';readonly array:CalculationArray}
export const ARRAY_CELL_LIMIT=1_000_000;
export function checkArraySize(rows:number,columns:number,maximum=ARRAY_CELL_LIMIT):number {
  assert(Number.isSafeInteger(rows)&&Number.isSafeInteger(columns)&&rows>0&&columns>0,'invalid','Invalid array dimensions');
  const count=rows*columns;
  assert(Number.isSafeInteger(count)&&count<=maximum,'limit','Formula array cell budget exceeded');
  return count;
}
export function createArray(rows:number,columns:number,get:(row:number,column:number)=>ArrayScalar,tick:()=>void,maximum=ARRAY_CELL_LIMIT):CalculationArray {
  checkArraySize(rows,columns,maximum);
  const values:ArrayScalar[]=[];
  for(let row=0;row<rows;row++)for(let column=0;column<columns;column++){tick();values.push(get(row,column));}
  return {rows,columns,values};
}
/** Excel expands singleton rows/columns independently. Coordinates absent
 * from a non-singleton operand carry #N/A, rather than wrapping its values. */
export function arrayAt(array:CalculationArray,row:number,column:number):ArrayScalar {
  const r=array.rows===1?0:row,c=array.columns===1?0:column;
  return r<array.rows&&c<array.columns?array.values[r*array.columns+c]!:{kind:'error',value:'#N/A'};
}
export const asArrayValue=(array:CalculationArray):ArrayValue=>({kind:'array-value',array});
export function freezeArray(array:CalculationArray,tick:()=>void):CalculationArray {
  const values=array.values.map(value=>{tick();return Object.freeze(value.kind==='blank'?{kind:'number' as const,value:0}:{...value});});
  return Object.freeze({rows:array.rows,columns:array.columns,values:Object.freeze(values)});
}
