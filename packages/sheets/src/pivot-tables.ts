// SPDX-License-Identifier: MIT
/** M42 local, native worksheet pivots. The result is materialized scalar cells
 * owned by a definition; ordinary UI edits cannot overwrite that rectangle.
 * Rebuild all affected output and cache data in the source edit transaction. */
import {assert,assertCellAddress} from '@office-ex/contracts';
import {patchCommand,previewModelPatch,cloneData,type DocumentSnapshot,type DocumentCommand,type PatchOperation,type SheetPivot,type SheetRange,type Sheet,type Cell,type PivotScalar,type DeepReadonly} from '@office-ex/core';
import type {WorkbookSnapshot} from './calculation.js';
export type PivotDefinition=DeepReadonly<SheetPivot>;
export type PivotInput=Omit<SheetPivot,'output'>;
export type PivotLayout=Omit<SheetPivot,'output'>&{row:number;column:number};
export interface PivotSource {headers:readonly string[];records:readonly (readonly PivotScalar[])[];shared:readonly (readonly PivotScalar[])[];indexes:readonly (readonly number[])[]}
export interface PivotProjection {source:PivotSource;output:SheetRange;table:SheetRange;cells:Readonly<Record<string,Cell>>;rowItems:readonly number[];columnItems:readonly number[];filterItem?:number}
const blank:PivotScalar={kind:'blank'};
const valueKey=(v:DeepReadonly<PivotScalar>)=>v.kind==='blank'?'blank':v.kind+':'+String(v.value);
const same=(a:unknown,b:unknown)=>JSON.stringify(a)===JSON.stringify(b);
const inside=(r:DeepReadonly<SheetRange>,row:number,column:number)=>row>=r.row&&row<r.row+r.rowCount&&column>=r.column&&column<r.column+r.columnCount;
export const pivotOverlaps=(a:DeepReadonly<SheetRange>,b:DeepReadonly<SheetRange>)=>a.row<b.row+b.rowCount&&b.row<a.row+a.rowCount&&a.column<b.column+b.columnCount&&b.column<a.column+a.columnCount;
export function pivotOwns(sheet:WorkbookSnapshot['sheets'][number],row:number,column:number):boolean{return !!sheet.pivot&&inside(sheet.pivot.output,row,column);}
function scalar(v:WorkbookSnapshot['sheets'][number]['cells'][string]|undefined):PivotScalar{
 const value=v?.value??blank;
 assert(['blank','number','string','boolean'].includes(value.kind),'unsupported','Pivot source requires literal scalar cells; formula/error sources are outside this profile');
 if(value.kind==='string')assert(value.value.length<=255&&!/[\x00-\x1f\ufffe\uffff]/.test(value.value)&&!/_x[0-9a-f]{4}_/i.test(value.value),'unsupported','Pivot text outside native cache profile');
 return cloneData(value) as PivotScalar;
}
export function readPivotSource(document:WorkbookSnapshot,sheetId:string,range:DeepReadonly<SheetRange>):PivotSource{
 assertCellAddress(range.row,range.column);assert(Number.isSafeInteger(range.rowCount)&&range.rowCount>=2&&range.rowCount<=10001&&Number.isSafeInteger(range.columnCount)&&range.columnCount>=2&&range.columnCount<=32&&range.rowCount*range.columnCount<=100000,'limit','Pivot source budget exceeded');
 assertCellAddress(range.row+range.rowCount-1,range.column+range.columnCount-1);
 const sheet=document.sheets.find(s=>s.id===sheetId);assert(sheet,'invalid','Pivot source sheet missing');
 assert(!sheet.merges.some(r=>pivotOverlaps(r,range))&&(!sheet.pivot||!pivotOverlaps(sheet.pivot.output,range)),'unsupported','Pivot source overlaps a merged or pivot range');
 // Spills into the source may not be represented by literal cell values.
 // A sheet containing formulas can have moving spill rectangles; explicitly
 // reject that source sheet until calculation-bound cache transport exists.
 assert(!Object.values(sheet.cells).some(c=>c.value.kind==='formula'),'unsupported','Pivot source sheet requires literal data without formula spill dependencies');
 const headers:string[]=[],names=new Set<string>();
 for(let col=0;col<range.columnCount;col++){
  const v=scalar(sheet.cells[range.row+':'+(range.column+col)]);
  assert(v.kind==='string'&&v.value.trim().length>0&&!names.has(v.value.toUpperCase()),'invalid','Pivot source needs unique nonempty text headers');
  names.add(v.value.toUpperCase());headers.push(v.value);
 }
 const records:PivotScalar[][]=[],indexes:number[][]=[],shared=Array.from({length:headers.length},()=>[] as PivotScalar[]),maps=shared.map(()=>new Map<string,number>());
 for(let row=1;row<range.rowCount;row++){
  const record:PivotScalar[]=[],indices:number[]=[];
  for(let col=0;col<headers.length;col++){
   const v=scalar(sheet.cells[(range.row+row)+':'+(range.column+col)]),key=valueKey(v),map=maps[col]!;
   let at=map.get(key);if(at===undefined){at=shared[col]!.length;map.set(key,at);shared[col]!.push(v);}
   record.push(v);indices.push(at);
  }
  records.push(record);indexes.push(indices);
 }
 return {headers,records,shared,indexes};
}
interface Acc {sum:number;count:number;n:number;min:number;max:number}
const accumulator=():Acc=>({sum:0,count:0,n:0,min:Infinity,max:-Infinity});
function accumulate(a:Acc,v:PivotScalar){if(v.kind==='blank'||v.kind==='string'&&!v.value.length)return;a.count++;if(v.kind==='number'){a.sum+=v.value;a.n++;a.min=Math.min(a.min,v.value);a.max=Math.max(a.max,v.value);}}
function result(a:Acc|undefined,aggregate:SheetPivot['aggregate']):PivotScalar{
 if(!a)return blank;
 let n:number;
 switch(aggregate){case 'count':n=a.count;break;case 'sum':n=a.sum;break;case 'average':if(!a.n)return blank;n=a.sum/a.n;break;case 'min':n=a.n?a.min:0;break;case 'max':n=a.n?a.max:0;break;}
 assert(Number.isFinite(n),'limit','Pivot aggregate exceeds numeric range');return {kind:'number',value:n};
}
const str=(value:string):PivotScalar=>({kind:'string',value});
function label(v:PivotScalar,blankCaption:string):PivotScalar{return v.kind==='blank'?str(blankCaption):v;}
export function projectPivot(document:WorkbookSnapshot,def:PivotDefinition|DeepReadonly<PivotLayout>):PivotProjection{
 const source=readPivotSource(document,def.sourceSheetId,def.source);
 const used=[def.rowField,def.valueField,...def.columnField!==undefined?[def.columnField]:[],...def.filterField!==undefined?[def.filterField]:[]];
 assert(used.every(i=>Number.isInteger(i)&&i>=0&&i<source.headers.length)&&new Set(used).size===used.length,'invalid','Choose distinct pivot fields');
 assert(['sum','count','average','min','max'].includes(def.aggregate),'invalid','Unknown aggregate');
 assert(!source.headers.some(h=>h.toUpperCase()===def.caption.toUpperCase()),'invalid','Pivot value caption conflicts with source field');
 const row='output'in def?def.output.row:def.row,column='output'in def?def.output.column:def.column;
 for(const f of [def.rowField,def.columnField,def.filterField])if(f!==undefined){
  const textKeys=source.shared[f]!.filter(v=>v.kind==='string').map(v=>(v as Extract<PivotScalar,{kind:'string'}>).value.toUpperCase());
  assert(new Set(textKeys).size===textKeys.length,'unsupported','Case-variant pivot group values require Excel collation support');
 }
 assert(def.allCaption==='(All)'&&def.blankCaption==='(blank)','unsupported','Only standard report-filter and blank captions are represented');
 const selected=def.filterValue===undefined?undefined:source.shared[def.filterField!]!.findIndex(v=>valueKey(v)===valueKey(def.filterValue!));
 assert(selected===undefined||selected>=0,'unsupported','Selected pivot filter value no longer exists');
 const rowSet=new Set<number>(),colSet=new Set<number>(),data=new Map<string,Acc>(),rowTotals=new Map<number,Acc>(),colTotals=new Map<number,Acc>(),total=accumulator();
 const add=(m:Map<any,Acc>,k:string|number,v:PivotScalar)=>{let a=m.get(k);if(!a){a=accumulator();m.set(k,a);}accumulate(a,v);};
 for(const [i,record]of source.records.entries()){
  const indices=source.indexes[i]!;
  if(selected!==undefined&&indices[def.filterField!]!==selected)continue;
  const r=indices[def.rowField]!,c=def.columnField===undefined?0:indices[def.columnField]!,v=record[def.valueField]!;
  rowSet.add(r);colSet.add(c);add(data,r+':'+c,v);add(rowTotals,r,v);add(colTotals,c,v);accumulate(total,v);
 }
 // Stable cache-item order, manual item order on the native pivot axes.
 const rowItems=[...rowSet].sort((a,b)=>a-b),columnItems=[...colSet].sort((a,b)=>a-b);
 assert(rowItems.length>0&&rowItems.length<=128&&columnItems.length>0&&columnItems.length<=128,'limit','Pivot axis group budget or empty result');
 const page=def.filterField===undefined?0:2,header=def.columnField===undefined?1:2,columns=def.columnField===undefined?2:columnItems.length+2;
 const table={row:row+page,column,rowCount:header+rowItems.length+1,columnCount:columns},output={...table,row,rowCount:table.rowCount+page};
 assert(output.rowCount*output.columnCount<=4096,'limit','Pivot output budget exceeded');assertCellAddress(output.row+output.rowCount-1,output.column+output.columnCount-1);
 const cells:Record<string,Cell>={};
 const put=(r:number,c:number,v:PivotScalar)=>{if(v.kind!=='blank')cells[r+':'+c]={value:v};};
 if(def.filterField!==undefined){put(row,column,str(source.headers[def.filterField]!));put(row,column+1,selected===undefined?str(def.allCaption):label(source.shared[def.filterField]![selected]!,def.blankCaption));}
 if(def.columnField!==undefined){put(table.row,column,str(def.caption));put(table.row,column+1,str(source.headers[def.columnField]!));}
 const head=table.row+header-1;put(head,column,str(source.headers[def.rowField]!));
 if(def.columnField===undefined)put(head,column+1,str(def.caption));
 else{columnItems.forEach((c,i)=>put(head,column+1+i,label(source.shared[def.columnField!]![c]!,def.blankCaption)));put(head,column+columns-1,str(def.totalCaption));}
 for(const [i,r]of rowItems.entries()){
  const at=head+1+i;put(at,column,label(source.shared[def.rowField]![r]!,def.blankCaption));
  if(def.columnField===undefined)put(at,column+1,result(rowTotals.get(r),def.aggregate));
  else{columnItems.forEach((c,j)=>put(at,column+1+j,result(data.get(r+':'+c),def.aggregate)));put(at,column+columns-1,result(rowTotals.get(r),def.aggregate));}
 }
 const last=head+1+rowItems.length;put(last,column,str(def.totalCaption));
 if(def.columnField!==undefined)columnItems.forEach((c,i)=>put(last,column+1+i,result(colTotals.get(c),def.aggregate)));
 put(last,column+columns-1,result(total,def.aggregate));
 return {source,output,table,cells,rowItems,columnItems,...selected!==undefined?{filterItem:selected}:{}};
}
function workbook(s:DocumentSnapshot):WorkbookSnapshot{assert(s.document.kind==='sheets','invalid','Expected workbook');return s.document;}
function sameRange(a:DeepReadonly<SheetRange>,b:DeepReadonly<SheetRange>){return a.row===b.row&&a.column===b.column&&a.rowCount===b.rowCount&&a.columnCount===b.columnCount;}
/** Verify materialized values and source graph. Imported unexpected results
 * remain protected instead of being silently rebuilt on open. */
export function validatePivotProfile(doc:WorkbookSnapshot):void{
 for(const sh of doc.sheets)if(sh.pivot){
  const p=projectPivot(doc,sh.pivot);assert(sameRange(sh.pivot.output,p.output),'unsupported','Pivot output dimensions do not match the source');
  for(let r=p.output.row;r<p.output.row+p.output.rowCount;r++)for(let c=p.output.column;c<p.output.column+p.output.columnCount;c++){
   const key=r+':'+c,actual=sh.cells[key]?.value??blank,expected=p.cells[key]?.value??blank;
   assert(same(actual,expected),'unsupported','Pivot output values are stale or outside the editable profile');
  }
 }
}
function materialize(doc:WorkbookSnapshot,sh:WorkbookSnapshot['sheets'][number],layout:DeepReadonly<PivotLayout>,old?:PivotDefinition):{pivot:SheetPivot;cells:Record<string,Cell>}{
 const p=projectPivot(doc,layout);assert(sh.id!==layout.sourceSheetId||!pivotOverlaps(p.output,layout.source),'invalid','Pivot output overlaps source');
 assert(!sh.charts&&!sh.tables&&!sh.autoFilter&&!sh.merges.some(r=>pivotOverlaps(r,p.output))&&!(sh.dataValidations??[]).some(rule=>rule.ranges.some(r=>pivotOverlaps(r,p.output))),'unsupported','Pivot destination overlaps another worksheet feature');
 assert(!doc.sheets.some(s=>s.pivot&&s.id!==sh.id&&s.pivot.sourceSheetId===sh.id&&pivotOverlaps(s.pivot.source,p.output)),'unsupported','Pivot output overlaps another source');
 const cells={...sh.cells} as Record<string,Cell>;
 for(let r=p.output.row;r<p.output.row+p.output.rowCount;r++)for(let c=p.output.column;c<p.output.column+p.output.columnCount;c++){
  const existing=cells[r+':'+c];assert(!existing||old&&inside(old.output,r,c),'conflict','Pivot would overwrite existing cells; choose an empty destination');
 }
 if(old)for(let r=old.output.row;r<old.output.row+old.output.rowCount;r++)for(let c=old.output.column;c<old.output.column+old.output.columnCount;c++)delete cells[r+':'+c];
 for(const [key,cell]of Object.entries(p.cells))cells[key]=cloneData(cell);
 const {row,column,...raw}=layout;
 const def=cloneData(Object.fromEntries(Object.entries(raw).filter(([,value])=>value!==undefined))) as unknown as PivotInput;
 return {pivot:{...def,output:p.output},cells};
}
export function createPivotTable(snapshot:DocumentSnapshot,targetSheetId:string,layout:PivotLayout,newSheetName?:string):DocumentCommand{
 const doc=workbook(snapshot),index=doc.sheets.findIndex(s=>s.id===targetSheetId);
 assert(newSheetName!==undefined?index<0:index>=0,'invalid','Invalid pivot destination');
 const sh:Sheet=index<0?{id:targetSheetId,name:newSheetName!,cells:{},rows:{},columns:{},merges:[]}:cloneData(doc.sheets[index]!) as Sheet;
 assert(!sh.pivot,'conflict','Only one pivot table per destination worksheet');
 assert(!doc.sheets.some(s=>s.pivot?.name.toUpperCase()===layout.name.toUpperCase()),'invalid','Duplicate pivot name');
 const result=materialize(doc,sh,layout),next={...sh,...result};
 const operations:PatchOperation[]=index<0?[{op:'splice',path:['sheets'],index:doc.sheets.length,deleteCount:0,items:[next]}]:[{op:'set',path:['sheets',index,'cells'],value:next.cells},{op:'set',path:['sheets',index,'pivot'],value:next.pivot}];
 const cmd=patchCommand(snapshot,'SHT-02',operations);previewModelPatch(snapshot,cmd);return cmd;
}
export function updatePivotTable(snapshot:DocumentSnapshot,targetSheetId:string,layout:PivotLayout):DocumentCommand{
 const doc=workbook(snapshot),index=doc.sheets.findIndex(s=>s.id===targetSheetId),sh=doc.sheets[index];assert(sh?.pivot,'invalid','No pivot table');
 assert(!doc.sheets.some(s=>s.id!==sh.id&&s.pivot?.name.toUpperCase()===layout.name.toUpperCase()),'invalid','Duplicate pivot name');
 const result=materialize(doc,sh,layout,sh.pivot),cmd=patchCommand(snapshot,'SHT-02',[{op:'set',path:['sheets',index,'cells'],value:result.cells},{op:'set',path:['sheets',index,'pivot'],value:result.pivot}]);previewModelPatch(snapshot,cmd);return cmd;
}
export function pivotLayout(p:PivotDefinition):PivotLayout{const {output,...def}=cloneData(p);return {...def,row:output.row,column:output.column};}
export function refreshPivotTable(snapshot:DocumentSnapshot,sheetId:string):DocumentCommand{
 const p=workbook(snapshot).sheets.find(s=>s.id===sheetId)?.pivot;assert(p,'invalid','No pivot table');return updatePivotTable(snapshot,sheetId,pivotLayout(p));
}
export function removePivotTable(snapshot:DocumentSnapshot,sheetId:string):DocumentCommand{
 const doc=workbook(snapshot),index=doc.sheets.findIndex(s=>s.id===sheetId),sh=doc.sheets[index];assert(sh?.pivot,'invalid','No pivot table');
 const cells={...sh.cells},out=sh.pivot.output;
 for(let r=out.row;r<out.row+out.rowCount;r++)for(let c=out.column;c<out.column+out.columnCount;c++)delete cells[r+':'+c];
 return patchCommand(snapshot,'SHT-02',[{op:'set',path:['sheets',index,'cells'],value:cells},{op:'delete',path:['sheets',index,'pivot']}]);
}
/** Common desktop edit gate. For ordinary edits project the candidate, check
 * owned output, refresh against changed literal sources and commit everything
 * as one revision. Explicit pivot management uses validated operations. */
export function preparePivotEdit(snapshot:DocumentSnapshot,command:DocumentCommand):DocumentCommand{
 if(snapshot.document.kind!=='sheets'||command.type!=='model.patch')return command;
 const doc=snapshot.document;
 const relevant=command.payload.operations.some(op=>op.path[0]==='sheets');
 if(!relevant||!doc.sheets.some(s=>s.pivot)&&!command.payload.operations.some(op=>op.path[2]==='pivot'||op.op==='splice'&&op.path[0]==='sheets'))return command;
 const next=previewModelPatch(snapshot,command).document;assert(next.kind==='sheets','invalid','Expected workbook');
 const explicit=command.payload.operations.some(op=>op.path[0]==='sheets'&&op.path[2]==='pivot'||op.op==='splice'&&op.path[0]==='sheets'&&op.items.some(x=>!!x&&typeof x==='object'&&'pivot'in x));
 if(explicit){validatePivotProfile(next);return command;}
 const operations=[...command.payload.operations];let changed=false;
 for(const sh of doc.sheets)if(sh.pivot){
  const index=next.sheets.findIndex(s=>s.id===sh.id),fresh=next.sheets[index];assert(fresh?.pivot&&same(fresh.pivot,sh.pivot),'unsupported','Remove pivot before changing dependent worksheet structure');
  for(let r=sh.pivot.output.row;r<sh.pivot.output.row+sh.pivot.output.rowCount;r++)for(let c:number=sh.pivot.output.column;c<sh.pivot.output.column+sh.pivot.output.columnCount;c++){
   const key=r+':'+c;assert(same(fresh.cells[key],sh.cells[key]),'unsupported','Pivot output cells are read-only; edit the pivot configuration');
  }
  const source=doc.sheets.find(s=>s.id===sh.pivot!.sourceSheetId),newSource=next.sheets.find(s=>s.id===sh.pivot!.sourceSheetId);assert(source&&newSource,'unsupported','Pivot source was removed');
  if(source.cells===newSource.cells)continue;
  const range=sh.pivot.source;let sourceChanged=false;
  for(let r=range.row;!sourceChanged&&r<range.row+range.rowCount;r++)for(let c=range.column;c<range.column+range.columnCount;c++)if(!same(source.cells[r+':'+c]?.value,newSource.cells[r+':'+c]?.value)){sourceChanged=true;break;}
  if(!sourceChanged)continue;
  const result=materialize(next,fresh,pivotLayout(sh.pivot),fresh.pivot);
  operations.push({op:'set',path:['sheets',index,'cells'],value:result.cells},{op:'set',path:['sheets',index,'pivot'],value:result.pivot});changed=true;
 }
 if(!changed){validatePivotProfile(next);return command;}
 const final=patchCommand(snapshot,command.payload.featureId,operations),projected=previewModelPatch(snapshot,final).document;assert(projected.kind==='sheets','invalid','Expected workbook');validatePivotProfile(projected);return final;
}
