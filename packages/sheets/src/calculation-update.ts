// SPDX-License-Identifier: MIT
/** Revision-bound workbook transport for a dedicated local worker. Values and
 * the small merge/table rectangles that obstruct spilling participate.
 * No calculation result or worker delta mutates the live document model. */
import {assert} from '@office-ex/contracts';
import {committedPathsBetween,validateCell,assertPlainData,validateSheetDefinedNames,type CellValue} from '@office-ex/core';
import type {CalculationWorkbook,WorkbookSnapshot} from './calculation.js';
import {copyVisibility,sameVisibility,validateVisibility,type CalculationVisibility} from './calculation-visibility.js';
type CalculationGeometry=Pick<CalculationWorkbook['sheets'][number],'merges'|'tables'>&CalculationVisibility;
type BlockRange={readonly row:number;readonly column:number;readonly rowCount:number;readonly columnCount:number};
function sameRange(a:BlockRange,b:BlockRange):boolean{return a.row===b.row&&a.column===b.column&&a.rowCount===b.rowCount&&a.columnCount===b.columnCount;}
function sameGeometry(a:CalculationGeometry,b:CalculationGeometry):boolean{
 const am=a.merges??[],bm=b.merges??[],at=a.tables??[],bt=b.tables??[];
 return sameVisibility(a,b)&&am.length===bm.length&&at.length===bt.length&&am.every((r,i)=>sameRange(r,bm[i]!))&&at.every((t,i)=>sameRange(t.range,bt[i]!.range));
}
function geometry(sheet:CalculationGeometry):CalculationGeometry{
 const copy=(r:BlockRange)=>({row:r.row,column:r.column,rowCount:r.rowCount,columnCount:r.columnCount});
 return {...copyVisibility(sheet),...sheet.merges?.length?{merges:sheet.merges.map(copy)}:{},...sheet.tables?.length?{tables:sheet.tables.map(t=>({range:copy(t.range)}))}:{}};
}
function validateGeometry(sheet:CalculationGeometry):void{
 validateVisibility(sheet);
 const valid=(r:BlockRange)=>r&&[r.row,r.column,r.rowCount,r.columnCount].every(v=>Number.isSafeInteger(v)&&v>=1)&&r.row+r.rowCount-1<=1048576&&r.column+r.columnCount-1<=16384;
 assert(sheet.merges===undefined||Array.isArray(sheet.merges)&&sheet.merges.length<=10000&&sheet.merges.every(valid),'invalid','Invalid calculation merge geometry');
 assert(sheet.tables===undefined||Array.isArray(sheet.tables)&&sheet.tables.length<=10000&&sheet.tables.every(t=>t&&valid(t.range)),'invalid','Invalid calculation table geometry');
}
export interface CalculationVersion {readonly revision:number;readonly document:CalculationWorkbook}
export type CalculationUpdate=
 |{readonly kind:'full';readonly revision:number;readonly document:CalculationWorkbook}
 |{readonly kind:'delta';readonly revision:number;readonly baseRevision:number;readonly documentId:string;readonly sheets:readonly {readonly id:string;readonly changes:readonly (readonly [string,CellValue|null])[]}[]};

function sameValue(a:CellValue|undefined,b:CellValue):boolean{
 if(!a||a.kind!==b.kind)return false;
 if(a.kind==='blank')return true;
 if(a.kind==='formula'&&b.kind==='formula')return a.source===b.source;
 if(a.kind==='string'&&b.kind==='string')return a.value===b.value&&JSON.stringify(a.phonetic??null)===JSON.stringify(b.phonetic??null);
 return 'value'in a&&'value'in b&&Object.is(a.value,b.value);
}
function full(document:WorkbookSnapshot,revision:number):CalculationUpdate{
 return {kind:'full',revision,document:{kind:'sheets',documentId:document.documentId,dateSystem:document.dateSystem,...(document.definedNames?.length?{definedNames:document.definedNames}:{}),sheets:document.sheets.map(s=>({id:s.id,name:s.name,...geometry(s),cells:Object.fromEntries(Object.entries(s.cells).map(([k,c])=>[k,{value:c.value}]))}))}};
}
export function createCalculationUpdate(previous:CalculationVersion|undefined,document:WorkbookSnapshot,revision:number):CalculationUpdate{
 const before=previous?.document;
 if(!previous||!before||before.documentId!==document.documentId||JSON.stringify(before.definedNames??[])!==JSON.stringify(document.definedNames??[])||(before.dateSystem??'1900')!==document.dateSystem||previous.revision>=revision||before.sheets.length!==document.sheets.length||before.sheets.some((s,i)=>s.id!==document.sheets[i]?.id||s.name!==document.sheets[i]?.name||!sameGeometry(s,document.sheets[i]!)))return full(document,revision);
 const sheets:{id:string;changes:[string,CellValue|null][]}[]=[];
 // Use only provenance issued by the immutable session authority, and only
 // for an adjacent acknowledged root. Structural edits and caller-created
 // snapshots must continue to use the complete comparison below.
 const paths=previous.revision+1===revision?committedPathsBetween(before,document):undefined;
 if(paths?.every(p=>p.length===4&&p[0]==='sheets'&&typeof p[1]==='number'&&p[2]==='cells'&&typeof p[3]==='string')){
  const keys=new Map<number,Set<string>>();
  for(const p of paths){const index=p[1] as number,list=keys.get(index)??new Set<string>();list.add(p[3] as string);keys.set(index,list);}
  for(const [i,list]of [...keys].sort(([a],[b])=>a-b)){
   const sheet=document.sheets[i]!,old=before.sheets[i]!,changes:[string,CellValue|null][]=[];
   for(const key of list){
    const next=sheet.cells[key]?.value,prior=old.cells[key]?.value;
    if(next===undefined){if(prior!==undefined)changes.push([key,null]);}
    else if(!sameValue(prior,next))changes.push([key,next]);
   }
   if(changes.length)sheets.push({id:sheet.id,changes});
  }
  return {kind:'delta',revision,baseRevision:previous.revision,documentId:document.documentId,sheets};
 }
 for(const [i,sheet]of document.sheets.entries()){
  const old=before.sheets[i]!;if(old.cells===sheet.cells)continue;
  const changes:[string,CellValue|null][]=[];
  const keys=Object.keys(sheet.cells),oldKeys=Object.keys(old.cells);let added=false;
  for(const key of keys){
   const cell=sheet.cells[key]!,prior=old.cells[key];
   if(cell===prior)continue; // immutable snapshots share unchanged cell identities
   if(!Object.hasOwn(old.cells,key))added=true;
   if(!sameValue(prior?.value,cell.value))changes.push([key,cell.value]);
  }
  if(added||keys.length!==oldKeys.length)for(const key of oldKeys)if(!Object.hasOwn(sheet.cells,key))changes.push([key,null]);
  if(changes.length)sheets.push({id:sheet.id,changes});
 }
 return {kind:'delta',revision,baseRevision:previous.revision,documentId:document.documentId,sheets};
}
/** Apply only to the exact acknowledged base. Retain unchanged sheet and
 * cell-map identities so the calculator can reuse its sparse indexes. */
export function applyCalculationUpdate(previous:CalculationVersion|undefined,update:CalculationUpdate):CalculationVersion{
 assert(Number.isSafeInteger(update.revision)&&update.revision>=0,'invalid','Invalid calculation revision');
 if(update.kind==='full'){assert(update.document.dateSystem===undefined||update.document.dateSystem==='1900'||update.document.dateSystem==='1904','invalid','Invalid calculation date system');for(const sheet of update.document.sheets)validateGeometry(sheet);validateSheetDefinedNames(update.document.definedNames,new Set(update.document.sheets.map(s=>s.id)));return {document:update.document,revision:update.revision};}
 assert(previous&&previous.revision===update.baseRevision&&update.revision>update.baseRevision&&previous.document.documentId===update.documentId,'conflict','Calculation delta base mismatch');
 const doc=previous.document,changed=new Map(update.sheets.map(s=>[s.id,s.changes]));
 assert(changed.size===update.sheets.length&&[...changed.keys()].every(id=>doc.sheets.some(s=>s.id===id)),'invalid','Invalid calculation delta sheet');
 if(!changed.size)return {document:doc,revision:update.revision};
 const sheets=doc.sheets.map(sheet=>{
  const changes=changed.get(sheet.id);if(!changes?.length)return sheet;
  const cells={...sheet.cells},seen=new Set<string>();
  for(const [key,value]of changes){
   assert(/^[1-9]\d{0,6}:[1-9]\d{0,4}$/.test(key)&&!seen.has(key),'invalid','Invalid calculation delta cell');seen.add(key);
   const [r,c]=key.split(':').map(Number);assert(r!<=1048576&&c!<=16384,'invalid','Calculation cell outside workbook');
   if(value===null)delete cells[key];else{assertPlainData(value);validateCell({value});cells[key]={value};}
  }
  return {...sheet,cells};
 });
 return {document:{...doc,sheets},revision:update.revision};
}


export interface PackedCalculationSheet extends CalculationGeometry {
 readonly id:string;readonly name:string;
 /** Pairs [row-major zero-based coordinate, finite numeric value]. The
  * maximum spreadsheet address is <2^34, exactly representable by Float64. */
 readonly numbers:Float64Array;
 readonly other:readonly (readonly [string,Exclude<CellValue,{kind:'number'}>])[];
}
export interface PackedCalculationFull {
 readonly kind:'packed-full';readonly revision:number;readonly documentId:string;readonly dateSystem?:'1900'|'1904';
 readonly sheets:readonly PackedCalculationSheet[];
 readonly definedNames?:CalculationWorkbook['definedNames'];
}
export type WorkerCalculationUpdate=CalculationUpdate|PackedCalculationFull;
const WIDTH=16384,HEIGHT=1048576,PACKED_CELL_LIMIT=1000000;
/** Large numeric workbooks use transferable buffers. No styling or original
 * data is detached: these buffers are newly allocated for this message. */
export function createWorkerCalculationUpdate(previous:CalculationVersion|undefined,document:WorkbookSnapshot,revision:number):WorkerCalculationUpdate{
 const before=previous?.document;
 if(previous&&before&&before.documentId===document.documentId&&(before.dateSystem??'1900')===document.dateSystem&&previous.revision<revision&&before.sheets.length===document.sheets.length&&before.sheets.every((s,i)=>s.id===document.sheets[i]?.id&&s.name===document.sheets[i]?.name))
  return createCalculationUpdate(previous,document,revision);
 const sheets:PackedCalculationSheet[]=[];
 let total=0;
 for(const sheet of document.sheets){
  const keys=Object.keys(sheet.cells);
  total+=keys.length;assert(total<=PACKED_CELL_LIMIT,'limit','Calculation transport cell budget exceeded');
  let count=0;for(const key of keys)if(sheet.cells[key]!.value.kind==='number')count++;
  const numbers=new Float64Array(count*2),other:[string,Exclude<CellValue,{kind:'number'}>][]=[];
  let offset=0;
  for(const key of keys){
   const value=sheet.cells[key]!.value;
   if(value.kind!=='number'){other.push([key,value]);continue;}
   const colon=key.indexOf(':'),r=Number(key.slice(0,colon)),c=Number(key.slice(colon+1));
   assert(Number.isSafeInteger(r)&&r>=1&&r<=HEIGHT&&Number.isSafeInteger(c)&&c>=1&&c<=WIDTH&&Number.isFinite(value.value),'invalid','Invalid numeric transport cell');
   numbers[offset++]=(r-1)*WIDTH+c-1;numbers[offset++]=value.value;
  }
  sheets.push({id:sheet.id,name:sheet.name,...geometry(sheet),numbers,other});
 }
 return {kind:'packed-full',documentId:document.documentId,dateSystem:document.dateSystem,revision,sheets,...(document.definedNames?.length?{definedNames:document.definedNames}:{})};
}
/** Worker boundary: validate the packed shape, coordinates, finite numbers
 * and duplicate cells before constructing a value-only workbook. */
export function unpackWorkerCalculationUpdate(update:WorkerCalculationUpdate):CalculationUpdate{
 if(update.kind!=='packed-full')return update;
 assert(update.dateSystem===undefined||update.dateSystem==='1900'||update.dateSystem==='1904','invalid','Invalid packed date system');
 assert(Number.isSafeInteger(update.revision)&&update.revision>=0&&typeof update.documentId==='string','invalid','Invalid packed calculation revision');
 assert(Array.isArray(update.sheets)&&update.sheets.length>0,'invalid','Invalid packed sheets');
 let count=0;const ids=new Set<string>();
 const sheets=update.sheets.map(sheet=>{
  assert(typeof sheet.id==='string'&&typeof sheet.name==='string'&&!ids.has(sheet.id),'invalid','Invalid packed sheet identity');ids.add(sheet.id);
  assert(sheet.numbers instanceof Float64Array&&sheet.numbers.length%2===0&&Array.isArray(sheet.other),'invalid','Invalid packed cell buffers');
  count+=sheet.numbers.length/2+sheet.other.length;assert(count<=PACKED_CELL_LIMIT,'limit','Calculation transport cell budget exceeded');
  const cells:Record<string,{value:CellValue}>={};
  for(let i=0;i<sheet.numbers.length;i+=2){
   const index=sheet.numbers[i]!,value=sheet.numbers[i+1]!;
   assert(Number.isSafeInteger(index)&&index>=0&&index<WIDTH*HEIGHT&&Number.isFinite(value),'invalid','Invalid packed number');
   const key=(Math.floor(index/WIDTH)+1)+':'+(index%WIDTH+1);
   assert(!Object.hasOwn(cells,key),'invalid','Duplicate packed cell');cells[key]={value:{kind:'number',value}};
  }
  for(const [key,value]of sheet.other){
   const m=/^([1-9]\d{0,6}):([1-9]\d{0,4})$/.exec(key);
   assert(m&&Number(m[1])<=HEIGHT&&Number(m[2])<=WIDTH&&!Object.hasOwn(cells,key),'invalid','Invalid or duplicate packed cell');
   assert(value&&['blank','string','boolean','error','formula'].includes(value.kind),'invalid','Invalid packed scalar type');
   assertPlainData(value);validateCell({value});
   cells[key]={value};
  }
  validateGeometry(sheet);
  return {id:sheet.id,name:sheet.name,...geometry(sheet),cells};
 });
 validateSheetDefinedNames(update.definedNames,ids);
 return {kind:'full',revision:update.revision,document:{kind:'sheets',documentId:update.documentId,dateSystem:update.dateSystem??'1900',sheets,...(update.definedNames?.length?{definedNames:update.definedNames}:{})}};
}
