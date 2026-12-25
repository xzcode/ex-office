// SPDX-License-Identifier: MIT
/** Bounded immutable worksheet page layout, shared by preview and print.
 * EMU geometry uses the same worksheet default dimensions as the grid. */
import {assert,OfficeError} from '@office-ex/contracts';
import {patchCommand,previewModelPatch,type DocumentSnapshot,type DocumentCommand,type SheetPrintSettings,type DeepReadonly,type SheetRange,type Cell,type CellStyle} from '@office-ex/core';
import {WorkbookCalculator,type WorkbookSnapshot,type CalculationResult,type CalculatedValue} from './calculation.js';
import {filterDataRows} from './data-operations.js';
import {formatCellValue} from './formatting.js';
import {assertCellRange,inside,overlap} from './commands.js';
type Sheet=WorkbookSnapshot['sheets'][number];
type PrintSettings=DeepReadonly<SheetPrintSettings>;
export const PRINT_PAPERS={a4:{width:210*36000,height:297*36000},a3:{width:297*36000,height:420*36000},letter:{width:8.5*914400,height:11*914400},legal:{width:8.5*914400,height:14*914400}} as const;
export const DEFAULT_PRINT_MARGINS=Object.freeze({left:640080,right:640080,top:685800,bottom:685800,header:274320,footer:274320});
export interface PrintAxisEntry {index:number;offset:number;size:number;repeated:boolean}
export interface SheetPrintCell {row:number;column:number;x:number;y:number;width:number;height:number;text:string;style?:DeepReadonly<CellStyle>;numeric:boolean}
export interface SheetPrintPage {
 sheetId:string;sheetName:string;number:number;width:number;height:number;scale:number;
 body:{x:number;y:number;width:number;height:number};rows:readonly PrintAxisEntry[];columns:readonly PrintAxisEntry[];
 cells:readonly SheetPrintCell[];gridLines:boolean;headings:boolean;header?:string;footer?:string;
 headerY:number;footerY:number;
}
export interface SheetPrintLayout {pages:readonly SheetPrintPage[];revision:number;warnings:readonly string[]}
export function changeSheetPrintSettings(snapshot:DocumentSnapshot,sheetId:string,settings:SheetPrintSettings|undefined):DocumentCommand{
 assert(snapshot.document.kind==='sheets','invalid','Expected workbook');const index=snapshot.document.sheets.findIndex(s=>s.id===sheetId);assert(index>=0,'invalid','Unknown sheet');
 const command=patchCommand(snapshot,'SHT-02',[settings?{op:'set',path:['sheets',index,'print'],value:settings}:{op:'delete',path:['sheets',index,'print']}]);previewModelPatch(snapshot,command);return command;
}
function usedArea(sh:Sheet,calc:CalculationResult):SheetRange{
 let top=Infinity,left=Infinity,bottom=0,right=0;
 const add=(r:number,c:number)=>{top=Math.min(top,r);left=Math.min(left,c);bottom=Math.max(bottom,r);right=Math.max(right,c);};
 for(const key of Object.keys(sh.cells)){const [r,c]=key.split(':').map(Number);add(r!,c!);}
 for(const m of sh.merges){add(m.row,m.column);add(m.row+m.rowCount-1,m.column+m.columnCount-1);}
 for(const result of calc.cells.values())if(result.spill?.anchor.sheetId===sh.id){const a=result.spill.anchor;add(a.row+result.spill.rowOffset,a.column+result.spill.columnOffset);}
 return bottom?{row:top,column:left,rowCount:bottom-top+1,columnCount:right-left+1}:{row:1,column:1,rowCount:1,columnCount:1};
}
interface AxisItem {index:number;size:number}
function axisGroups(items:readonly AxisItem[],repeat:readonly AxisItem[],capacity:number,breaks:ReadonlySet<number>,maxGroups=500):AxisItem[][]{
 const out:AxisItem[][]=[];const reserved=repeat.reduce((n,v)=>n+v.size,0);
 assert(reserved<=capacity,'limit','Repeated print titles do not fit a page');
 let group:AxisItem[]=[...repeat],size=reserved,data=0;
 const flush=()=>{if(group.length){out.push(group);assert(out.length<=maxGroups,'limit','Print page budget exceeded');}group=[...repeat];size=reserved;data=0;};
 let last=repeat.at(-1)?.index??0;
 for(const item of items){
  const manual=[...breaks].some(b=>b>last&&b<=item.index);
  if(data&&(manual||size+item.size>capacity+0.001))flush();
  assert(size+item.size<=capacity+0.001,'limit','A row or column does not fit the printable page');
  group.push(item);size+=item.size;data++;last=item.index;
 }
 if(group.length)out.push(group);
 return out;
}
function splitAxis(items:AxisItem[],title:PrintSettings['repeatRows'],start:number,end:number):{main:AxisItem[];repeat:AxisItem[]}{
 if(!title)return {main:items,repeat:[]};
 // Repeat titles may be wholly before the print area or a prefix of it.
 assert(title.first<=start&&(title.last<start||title.last<=end),'unsupported','Print titles must precede or form the first rows/columns of the area');
 return {main:items.filter(v=>v.index<title.first||v.index>title.last),repeat:items.filter(v=>v.index>=title.first&&v.index<=title.last)};
}
const cssError=()=>new OfficeError('unsupported','pdf.sheets-print-rules-unavailable');
function headerText(template:string|undefined,page:number,total:number,sh:Sheet,book:WorkbookSnapshot):string|undefined{
 return template?.replace(/&([&PNAF])/g,(_,k)=>k==='&'?'&':k==='P'?String(page):k==='N'?String(total):k==='A'?sh.name:book.title);
}
export function layoutSheetsPrint(snapshot:DocumentSnapshot,options:{now?:()=>number;deadline?:number}={}):SheetPrintLayout{
 assert(snapshot.document.kind==='sheets','invalid','Expected workbook');const book=snapshot.document;
 // Keep the historical guard for workbooks with no deliberate page setup.
 if(!book.sheets.some(s=>s.print&&(s.print.paper||s.print.area||s.print.scale||s.print.fit||s.print.repeatRows||s.print.repeatColumns||s.print.rowBreaks||s.print.columnBreaks||s.print.header||s.print.footer)))throw cssError();
 const calc=new WorkbookCalculator().calculate(book,{maxSteps:5_000_000,...options});
 const pages:SheetPrintPage[]=[],warnings=new Set<string>();let placements=0,work=0;
 for(const sh of book.sheets){
  const p=sh.print??{},area=p.area??usedArea(sh,calc);
  assertCellRange(area,100000);
  // Reject features that have no faithful print projection yet, rather
  // than silently dropping graphical or conditional styles.
  if(sh.charts?.length||sh.conditionalRules?.length||sh.tables?.length||sh.view?.rightToLeft)throw cssError();
  const rowsTitle=p.repeatRows,colsTitle=p.repeatColumns,firstRow=Math.min(area.row,rowsTitle?.first??area.row),firstCol=Math.min(area.column,colsTitle?.first??area.column),lastRow=area.row+area.rowCount-1,lastCol=area.column+area.columnCount-1;
  assert(lastRow-firstRow+1<=100000&&lastCol-firstCol+1<=16384,'limit','Print axis budget exceeded');
  const hidden=sh.autoFilter?filterDataRows(snapshot,sh.id,sh.autoFilter).hidden:new Set<number>();
  const rows:AxisItem[]=[],cols:AxisItem[]=[];
  for(let r=firstRow;r<=lastRow;r++)if((r>=area.row||rowsTitle&&r>=rowsTitle.first&&r<=rowsTitle.last)&&!sh.rows[r]?.hidden&&!hidden.has(r))rows.push({index:r,size:sh.rows[r]?.height??sh.defaultGeometry?.rowHeight??24*9525});
  for(let c=firstCol;c<=lastCol;c++)if((c>=area.column||colsTitle&&c>=colsTitle.first&&c<=colsTitle.last)&&!sh.columns[c]?.hidden)cols.push({index:c,size:sh.columns[c]?.width??sh.defaultGeometry?.columnWidth??104*9525});
  assert(rows.length&&cols.length,'invalid','Print area has no visible cells');
  const ra=splitAxis(rows,rowsTitle,area.row,lastRow),ca=splitAxis(cols,colsTitle,area.column,lastCol);
  assert(ra.repeat.length<=1024&&ca.repeat.length<=1024,'limit','Repeated title budget exceeded');
  const paper=PRINT_PAPERS[p.paper??'a4'],width=p.orientation==='landscape'?paper.height:paper.width,height=p.orientation==='landscape'?paper.width:paper.height,m=p.margins??DEFAULT_PRINT_MARGINS;
  const availableW=width-m.left-m.right,availableH=height-m.top-m.bottom;
  assert(availableW>0&&availableH>0&&m.header<=m.top&&m.footer<=m.bottom,'invalid','Invalid printable margins');
  assert(!p.header||m.header>=120000&&m.header+120000<=m.top,'invalid','Header does not fit the margin');assert(!p.footer||m.footer>=120000&&m.footer+120000<=m.bottom,'invalid','Footer does not fit the margin');
  const headingW=p.headings?36*9525:0,headingH=p.headings?20*9525:0;
  const manualRows=new Set(p.rowBreaks??[]),manualCols=new Set(p.columnBreaks??[]);
  assert(!p.fit||!manualRows.size&&!manualCols.size,'invalid','Fit and manual breaks cannot combine');
  assert(!rowsTitle||![...manualRows].some(b=>b>rowsTitle.first&&b<=rowsTitle.last),'unsupported','Manual break divides repeated rows');
  assert(!colsTitle||![...manualCols].some(b=>b>colsTitle.first&&b<=colsTitle.last),'unsupported','Manual break divides repeated columns');
  const groups=(scale:number)=>{if(options.now&&options.deadline!==undefined)assert(options.now()<=options.deadline,'limit','Print layout deadline exceeded');return {r:axisGroups(ra.main,ra.repeat,availableH/scale-headingH,manualRows),c:axisGroups(ca.main,ca.repeat,availableW/scale-headingW,manualCols)};};
  let scale=(p.scale??100)/100,groupset:ReturnType<typeof groups>|undefined;
  if(p.fit){
   for(let pct=100;pct>=10;pct--){try{const g=groups(pct/100);if((!p.fit.width||g.c.length<=p.fit.width)&&(!p.fit.height||g.r.length<=p.fit.height)){groupset=g;scale=pct/100;break;}}catch(e){if(!(e instanceof OfficeError)||e.code!=='limit')throw e;}}
   assert(groupset,'limit','Print fit target cannot be met at minimum scale');
  }else groupset=groups(scale);
  const {r:rg,c:cg}=groupset;
  assert(rg.length*cg.length+pages.length<=500,'limit','Print page budget exceeded');
  const combinations=p.order==='overThenDown'?rg.flatMap(r=>cg.map(c=>({r,c}))):cg.flatMap(c=>rg.map(r=>({r,c})));
  for(const {r,c}of combinations){
   if(options.now&&options.deadline!==undefined)assert(options.now()<=options.deadline,'limit','Print layout deadline exceeded');
   assert((placements+=r.length*c.length)<=100000,'limit','Print cell budget exceeded');
   const bodyW=(c.reduce((n,v)=>n+v.size,0)+headingW)*scale,bodyH=(r.reduce((n,v)=>n+v.size,0)+headingH)*scale;
   const x=m.left+(p.horizontalCentered?(availableW-bodyW)/2:0),y=m.top+(p.verticalCentered?(availableH-bodyH)/2:0);
   let xx=x+headingW*scale,yy=y+headingH*scale;
   const rowEntries=r.map(v=>{const e={index:v.index,offset:yy,size:v.size*scale,repeated:ra.repeat.some(t=>t.index===v.index)};yy+=e.size;return e;});
   const colEntries=c.map(v=>{const e={index:v.index,offset:xx,size:v.size*scale,repeated:ca.repeat.some(t=>t.index===v.index)};xx+=e.size;return e;});
   const rmap=new Map(rowEntries.map(e=>[e.index,e])),cmap=new Map(colEntries.map(e=>[e.index,e])),covered=new Set<string>(),merged=new Map<string,{width:number;height:number}>();
   for(const merge of sh.merges){
    const r1=rmap.get(merge.row),c1=cmap.get(merge.column);
    const rr=rowEntries.filter(e=>e.index>=merge.row&&e.index<merge.row+merge.rowCount),cc=colEntries.filter(e=>e.index>=merge.column&&e.index<merge.column+merge.columnCount);
    if(!rr.length||!cc.length)continue;
    assert(r1&&c1&&rr.length===merge.rowCount&&cc.length===merge.columnCount,'unsupported','A merged cell crosses a print page or hidden boundary');
    merged.set(merge.row+':'+merge.column,{height:rr.reduce((n,v)=>n+v.size,0),width:cc.reduce((n,v)=>n+v.size,0)});
    for(const re of rr)for(const ce of cc)if(re.index!==merge.row||ce.index!==merge.column)covered.add(re.index+':'+ce.index);
   }
   const cells:SheetPrintCell[]=[];
   for(const re of rowEntries)for(const ce of colEntries){
    assert(++work<=100000,'limit','Print placement budget exceeded');const key=re.index+':'+ce.index;if(covered.has(key))continue;
    const cell=sh.cells[key],result=calc.get(sh.id,re.index,ce.index);
    assert(!cell?.richText,'unsupported','Rich cell text printing outside profile');assert(!cell?.style?.diagonalBorder,'unsupported','Diagonal cell border printing outside profile');
    let value:CalculatedValue=cell?.value.kind==='formula'||result.spill?(()=>{assert((result.state==='valid'||result.state==='error')&&result.value,'unsupported','Print requires current formula results');return result.value;})():cell?.value??{kind:'blank'};
    const style=cell?.style;assert(!cell?.styleId,'unsupported','Generic cell style printing outside profile');
    const text=formatCellValue(value,cell?.numberFormat??'General',{dateSystem:book.dateSystem});
    const span=merged.get(key);
    if(text||style||p.gridLines||span)cells.push({row:re.index,column:ce.index,x:ce.offset,y:re.offset,width:span?.width??ce.size,height:span?.height??re.size,text,numeric:value.kind==='number',...style?{style}:{}});
   }
   pages.push({sheetId:sh.id,sheetName:sh.name,number:pages.length+1,width,height,scale,body:{x,y,width:bodyW,height:bodyH},rows:rowEntries,columns:colEntries,cells,gridLines:!!p.gridLines,headings:!!p.headings,headerY:m.header,footerY:height-m.footer});
  }
 }
 const total=pages.length;for(const page of pages){const sh=book.sheets.find(s=>s.id===page.sheetId)!,p=sh.print;if(p?.header)page.header=headerText(p.header,page.number,total,sh,book);if(p?.footer)page.footer=headerText(p.footer,page.number,total,sh,book);}
 return {pages,revision:snapshot.revision,warnings:[...warnings]};
}
