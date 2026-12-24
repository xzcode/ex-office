// SPDX-License-Identifier: MIT
import {assert} from '@office-ex/contracts';
import {patchCommand,previewModelPatch,sheetPasswordHash,cloneData,type DocumentSnapshot,type DocumentCommand,type ProtectionScope,type CellProtection,type SheetEditRange,type Cell,type SheetRange,type SheetProtection} from '@office-ex/core';
import {assertCellRange} from './commands.js';
function book(s:DocumentSnapshot){assert(s.document.kind==='sheets','invalid','Expected workbook');return s.document;}
export function setCellProtection(s:DocumentSnapshot,sheetId:string,range:SheetRange,locked:boolean,hidden:boolean):DocumentCommand{
 const d=book(s),i=d.sheets.findIndex(sh=>sh.id===sheetId),sh=d.sheets[i];assert(sh&&!sh.protection,'unsupported','Unprotect worksheet before changing cell locks');
 assertCellRange(range,100000);const cells={...sh.cells} as Record<string,Cell>;
 for(let r=range.row;r<range.row+range.rowCount;r++)for(let c=range.column;c<range.column+range.columnCount;c++){
  const key=r+':'+c,prior=cells[key],p:CellProtection={...!locked?{locked:false}:{},...hidden?{hidden:true}:{}};
  const next={...prior,value:prior?.value??{kind:'blank' as const}};
  if(Object.keys(p).length)next.protection=p;else delete next.protection;
  if(next.value.kind==='blank'&&Object.keys(next).length===1)delete cells[key];else cells[key]=next;
 }
 return patchCommand(s,'SHT-02',[{op:'set',path:['sheets',i,'cells'],value:cells}]);
}
export function protectWorksheet(s:DocumentSnapshot,sheetId:string,password:string,ranges:readonly SheetEditRange[]=[]):DocumentCommand{
 const d=book(s),i=d.sheets.findIndex(sh=>sh.id===sheetId);assert(i>=0&&!d.sheets[i]!.protection,'invalid','Worksheet already protected');
 const protection:SheetProtection={...password?{passwordHash:sheetPasswordHash(password)}:{},...ranges.length?{editableRanges:cloneData(ranges) as SheetEditRange[]}:{}};
 const c=patchCommand(s,'SHT-02',[{op:'set',path:['sheets',i,'protection'],value:protection}]);previewModelPatch(s,c);return c;
}
export function protectWorkbook(s:DocumentSnapshot,password:string):DocumentCommand{
 assert(!book(s).protection,'invalid','Workbook already protected');
 return patchCommand(s,'SHT-02',[{op:'set',path:['protection'],value:password?{passwordHash:sheetPasswordHash(password)}:{}}]);
}
export function unprotect(s:DocumentSnapshot,scope:ProtectionScope,password:string):DocumentCommand{
 book(s);return {type:'sheets.unprotect',documentId:s.document.documentId,expectedRevision:s.revision,payload:{scope,password}};
}
