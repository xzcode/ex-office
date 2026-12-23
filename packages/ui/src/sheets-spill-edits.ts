// SPDX-License-Identifier: MIT
import type {DocumentSnapshot,DocumentCommand,CellValue} from '@office-ex/core';
import type {CalculationCell} from '@office-ex/sheets';

/** A derived array cell is editable only when the same atomic operation
 * also replaces/removes its owning formula. Formatting remains independent. */
export function blockedSpillEdit(snapshot:DocumentSnapshot,command:DocumentCommand,calculation:ReadonlyMap<string,CalculationCell>|undefined):{sheetId:string;row:number;column:number}|undefined{
 if(snapshot.document.kind!=='sheets'||command.type!=='model.patch'||!calculation)return;
 const document=snapshot.document,edits=new Map<string,Map<string,CellValue|undefined>>(),maps=new Map<string,Readonly<Record<string,{value:CellValue}>>|undefined>();
 for(const op of command.payload.operations){
  const p=op.path;if(p[0]!=='sheets'||typeof p[1]!=='number'||p[2]!=='cells')continue;const sheet=document.sheets[p[1]];if(!sheet)continue;
  if(p.length===3){if(op.op==='set')maps.set(sheet.id,op.value as Readonly<Record<string,{value:CellValue}>>);else if(op.op==='delete')maps.set(sheet.id,undefined);continue;}
  if(typeof p[3]!=='string')continue;let value:CellValue|undefined;
  if(p.length===4){if(op.op==='set')value=(op.value as {value:CellValue}).value;else if(op.op!=='delete')continue;}
  else if(p.length===5&&p[4]==='value'){if(op.op==='set')value=op.value as CellValue;else if(op.op!=='delete')continue;}
  else continue;
  const changes=edits.get(sheet.id)??new Map<string,CellValue|undefined>();changes.set(p[3],value);edits.set(sheet.id,changes);
 }
 const same=(a:CellValue|undefined,b:CellValue|undefined)=>JSON.stringify(a??{kind:'blank'})===JSON.stringify(b??{kind:'blank'});
 for(const result of calculation.values()){
  const spill=result.spill;if(!spill||!spill.rowOffset&&!spill.columnOffset)continue;const anchor=spill.anchor,sheet=document.sheets.find(s=>s.id===anchor.sheetId);if(!sheet)continue;
  const anchorKey=anchor.row+':'+anchor.column,key=(anchor.row+spill.rowOffset)+':'+(anchor.column+spill.columnOffset),source=sheet.cells[anchorKey]?.value;
  if(source?.kind!=='formula')continue;
  const changes=edits.get(sheet.id),whole=maps.has(sheet.id),mapped=maps.get(sheet.id);
  const has=(k:string)=>!!changes?.has(k)||whole,next=(k:string)=>changes?.has(k)?changes.get(k):mapped?.[k]?.value;
  if(has(anchorKey)&&!same(source,next(anchorKey)))continue;
  if(has(key)&&!same(sheet.cells[key]?.value,next(key)))return anchor;
 }
}
