// SPDX-License-Identifier: MIT
/** Legacy SpreadsheetML worksheet/workbook edit protection. This is not
 * encryption or an access-control boundary. Only the verifier is persisted. */
import {assert} from '@office-ex/contracts';
import type {SheetsDocument,Sheet,Cell,SheetRange} from './model.js';
import type {DeepReadonly} from './session.js';
export type ProtectionScope={kind:'workbook'}|{kind:'sheet';sheetId:string};
export function sheetPasswordHash(password:string):string{
 assert(typeof password==='string'&&password.length<=15&&/^[\x20-\x7e]*$/.test(password),'unsupported','Protection passwords must be at most 15 printable ASCII characters');
 let hash=0;
 for(let i=0;i<password.length;i++){const v=password.charCodeAt(i)<<(i+1);hash^=(v&0x7fff)|(v>>>15);}
 return ((hash^password.length^0xCE4B)&0xffff).toString(16).toUpperCase().padStart(4,'0');
}
export function verifySheetPassword(hash:string|undefined,password:string):void{
 assert(hash===undefined||sheetPasswordHash(password)===hash,'invalid','Incorrect protection password');
}
type Sh=DeepReadonly<Sheet>;
const inside=(r:DeepReadonly<SheetRange>,row:number,column:number)=>row>=r.row&&row<r.row+r.rowCount&&column>=r.column&&column<r.column+r.columnCount;
export function canEditProtectedCell(sheet:Sh,row:number,column:number):boolean{
 return !sheet.protection||sheet.cells[row+':'+column]?.protection?.locked===false||!!sheet.protection.editableRanges?.some(r=>inside(r.range,row,column));
}
export function isHiddenFormula(sheet:Sh,row:number,column:number):boolean{
 const cell=sheet.cells[row+':'+column];return !!sheet.protection&&cell?.value.kind==='formula'&&cell.protection?.hidden===true;
}
export function hasHiddenFormulas(doc:DeepReadonly<SheetsDocument>):boolean{return doc.sheets.some(s=>s.protection&&Object.values(s.cells).some(c=>c.protection?.hidden&&c.value.kind==='formula'));}
function stable(v:unknown):string{
 if(v===undefined)return 'undefined';
 if(v===null||typeof v!=='object')return JSON.stringify(v);
 if(Array.isArray(v))return '['+v.map(stable).join(',')+']';
 return '{'+Object.entries(v).sort(([a],[b])=>a.localeCompare(b)).map(([k,x])=>JSON.stringify(k)+':'+stable(x)).join(',')+'}';
}
const same=(a:unknown,b:unknown)=>a===b||stable(a)===stable(b);
const format=(cell:DeepReadonly<Cell>|undefined)=>{if(!cell)return {};const {value,richText,...rest}=cell;return rest;};
/** Called by the session mutation authority after validating a candidate.
 * Compare stable sheet IDs, not patch paths. This covers whole-sheet/cell-map
 * patches, cross-sheet rewrites and batch operations as well as single edits. */
export function assertSheetProtectionTransition(before:DeepReadonly<SheetsDocument>,after:DeepReadonly<SheetsDocument>,unprotect?:ProtectionScope):void{
 if(before.protection){
  const authorized=unprotect?.kind==='workbook';
  assert(authorized?!after.protection:same(before.protection,after.protection),'unsupported','Workbook protection must be removed with the password command');
  assert(same(before.sheets.map(s=>[s.id,s.name]),after.sheets.map(s=>[s.id,s.name])),'unsupported','Workbook structure is protected');
 }
 const protectedSheets=before.sheets.filter(s=>s.protection);
 if(protectedSheets.length){
  assert(same(before.definedNames,after.definedNames)&&same(before.dateSystem,after.dateSystem)&&same(before.namedCellStyles,after.namedCellStyles)&&same(before.styles,after.styles)&&same(before.defaultTextStyle,after.defaultTextStyle),'unsupported','Workbook-wide edits may affect a protected worksheet');
 }
 for(const sheet of protectedSheets){
  const next=after.sheets.find(s=>s.id===sheet.id);assert(next,'unsupported','Remove worksheet protection before deleting the sheet');
  const authorized=unprotect?.kind==='sheet'&&unprotect.sheetId===sheet.id;
  assert(authorized?!next.protection:same(sheet.protection,next.protection),'unsupported','Worksheet protection must be removed with the password command');
  const {cells,protection,view,name,...meta}=sheet,{cells:other,protection:nextProtection,view:nextView,name:nextName,...otherMeta}=next;
  assert(same(meta,otherMeta),'unsupported','Worksheet structure or objects are protected');
  if(cells===other)continue;
  for(const key of new Set([...Object.keys(cells),...Object.keys(other)])){
   const a=cells[key],b=other[key];if(same(a,b))continue;
   const [row,column]=key.split(':').map(Number);
   assert(canEditProtectedCell(sheet,row!,column!),'unsupported','Cell is locked on a protected worksheet');
   assert(same(format(a),format(b)),'unsupported','Cell formatting or lock state is protected');
  }
 }
}
