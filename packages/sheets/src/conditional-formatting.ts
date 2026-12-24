// SPDX-License-Identifier: MIT
/** Conditional formatting is a bounded derived projection, never a mutation of
 * cell styles. The recalculation worker owns both value and expression results. */
import {assert,OfficeError} from '@office-ex/contracts';
import {validateSheetConditionalRules,type SheetConditionalRule,type ConditionalThreshold,type ConditionalIconSet,type ConditionalCellStyle,type DeepReadonly,type Color,type SheetRange} from '@office-ex/core';
import {parseFormula,formulaIsSupported,walkFormula} from './formula.js';
import {visibleDefinedNames} from './defined-names.js';
import {shiftFormula} from './commands.js';
import {calculationKey,type CalculationWorkbook,type CalculationResult,type CalculatedValue,type WorkbookSnapshot} from './calculation.js';
import {conditionalCellStyle} from './formatting.js';
type Rule=DeepReadonly<SheetConditionalRule>;
type Rgba=Extract<Color,{kind:'rgba'}>;
export interface ConditionalAppearance extends ConditionalCellStyle {
 readonly bar?:{readonly color:Color;readonly fraction:number};
 readonly icon?:{readonly set:ConditionalIconSet;readonly index:number};
 readonly hideValue?:true;
}
export interface ConditionalProjection {readonly cells:ReadonlyMap<string,DeepReadonly<ConditionalAppearance>>;readonly incomplete:boolean}
export interface ConditionalRuleSheet {readonly sheetId:string;readonly rules:readonly Rule[]}
const inside=(ranges:readonly DeepReadonly<SheetRange>[],r:number,c:number,tick:()=>void)=>ranges.some(x=>{tick();return r>=x.row&&r<x.row+x.rowCount&&c>=x.column&&c<x.column+x.columnCount;});
export function validateConditionalProfile(document:WorkbookSnapshot):void{
 for(const sheet of document.sheets){
  validateSheetConditionalRules(sheet.conditionalRules);
  for(const rule of sheet.conditionalRules??[])if(rule.type==='expression'){
   const ast=parseFormula(rule.formula);
   assert(formulaIsSupported(ast,visibleDefinedNames(document,sheet.id)),'unsupported','Unsupported conditional formula');
   if(rule.ranges.length>1)walkFormula(ast,n=>{
    if(n.kind==='reference')assert(n.rowAbsolute&&n.columnAbsolute,'unsupported','Relative multi-area conditional formula outside profile');
    if(n.kind==='range')assert([n.start,n.end].every(r=>(n.axis==='columns'||r.rowAbsolute)&&(n.axis==='rows'||r.columnAbsolute)),'unsupported','Relative multi-area conditional formula outside profile');
   });
  }
 }
}
const keyOf=(v:CalculatedValue):string|undefined=>v.kind==='blank'||v.kind==='error'||v.kind==='string'&&!v.value.length?undefined:v.kind+':'+String(v.kind==='string'?v.value.toUpperCase():v.value);
function threshold(t:DeepReadonly<ConditionalThreshold>,sorted:readonly number[]):number{
 const min=sorted[0]!,max=sorted.at(-1)!;
 if(t.type==='min')return min;if(t.type==='max')return max;if(t.type==='num')return t.value!;
 if(t.type==='percent')return min*(1-t.value!/100)+max*(t.value!/100);
 const pos=(sorted.length-1)*t.value!/100,i=Math.floor(pos),fraction=pos-i;
 return sorted[i]!*(1-fraction)+sorted[Math.min(i+1,sorted.length-1)]!*fraction;
}
function fraction(n:number,a:number,b:number):number{
 if(b===a)return 1;
 if(n<=a)return 0;if(n>=b)return 1;
 if(Number.isFinite(b-a))return (n-a)/(b-a);
 // Normalize first when the span would overflow binary64.
 const max=Math.max(Math.abs(a),Math.abs(b),Math.abs(n),1);
 return Math.max(0,Math.min(1,((n/max)-(a/max))/((b/max)-(a/max))));
}
function mix(a:Color,b:Color,f:number):Rgba{
 assert(a.kind==='rgba'&&b.kind==='rgba','invalid','Conditional color is not RGB');
 const blend=(x:number,y:number)=>Math.round(x+(y-x)*f);
 return {kind:'rgba',red:blend(a.red,b.red),green:blend(a.green,b.green),blue:blend(a.blue,b.blue),alpha:255};
}
interface Entry {row:number;column:number;key:string;value:CalculatedValue|undefined}
export function projectConditionalFormatting(document:CalculationWorkbook,groups:readonly ConditionalRuleSheet[],calculation:CalculationResult,now?:()=>number,deadline?:number):ConditionalProjection{
 const cells=new Map<string,ConditionalAppearance>();let incomplete=false,work=0;
 const tick=()=>{assert(++work<=3_000_000,'limit','Conditional projection budget exceeded');if(now&&deadline!==undefined&&work%64===0)assert(now()<=deadline,'limit','Conditional projection deadline exceeded');};
 try{
  for(const group of groups){
   if(!group.rules.length)continue;
   const sheet=document.sheets.find(s=>s.id===group.sheetId);assert(sheet,'invalid','Unknown conditional sheet');
   validateSheetConditionalRules(group.rules);
   const entries=new Map<string,Entry>();
   const add=(row:number,column:number,value:CalculatedValue|undefined)=>{tick();const key=calculationKey(sheet.id,row,column);entries.set(key,{row,column,key,value});};
   for(const [key,c]of Object.entries(sheet.cells)){
    const [r,col]=key.split(':').map(Number);
    const result=c.value.kind==='formula'?calculation.get(sheet.id,r!,col!):undefined;
    add(r!,col!,result?result.state==='valid'||result.state==='error'?result.value:undefined:c.value.kind==='formula'?undefined:c.value);
   }
   // A spill child has no source cell; include it in visual statistics.
   for(const result of calculation.cells.values())if(result.spill?.anchor.sheetId===sheet.id){const s=result.spill;add(s.anchor.row+s.rowOffset,s.anchor.column+s.columnOffset,result.state==='valid'||result.state==='error'?result.value:undefined);}
   const stopped=new Set<string>();
   for(const rule of group.rules){
    const matched:Entry[]=[];
    for(const e of entries.values())if(inside(rule.ranges,e.row,e.column,tick))matched.push(e);
    const apply=(e:Entry,appearance:ConditionalAppearance)=>{
     tick();if(stopped.has(e.key))return;
     const prev=cells.get(e.key)??{},next={...appearance};
     if(appearance.bar&&prev.bar||appearance.icon&&prev.icon)delete (next as {hideValue?:true}).hideValue;
     const merged={...next,...prev};
     cells.set(e.key,merged);if(rule.stopIfTrue)stopped.add(e.key);
    };
    if(rule.type==='expression'){
     // All target positions are evaluated, including blanks, against the
     // original calculated workbook. No hypothetical candidate is inserted.
     const base=rule.ranges[0]!,ast=parseFormula(rule.formula);
     if(!formulaIsSupported(ast,visibleDefinedNames(document,sheet.id))){incomplete=true;continue;}
     const seen=new Set<string>(),pending:Entry[]=[];let complete=true;
     for(const range of rule.ranges)for(let r=range.row;r<range.row+range.rowCount;r++)for(let c=range.column;c<range.column+range.columnCount;c++){
      tick();const key=calculationKey(sheet.id,r,c);if(seen.has(key)||stopped.has(key))continue;seen.add(key);
      try{
       const source=r===base.row&&c===base.column?rule.formula:shiftFormula(rule.formula,r-base.row,c-base.column,{document,sheetId:sheet.id});
       const result=calculation.evaluate(sheet.id,source);
       if(result.state==='unsupported'||result.state==='stale'||result.array&&result.array.values.length!==1){complete=false;continue;}
       if(result.state==='valid'&&result.value&&(result.value.kind==='boolean'&&result.value.value||result.value.kind==='number'&&result.value.value!==0))pending.push(entries.get(key)??{row:r,column:c,key,value:{kind:'blank'}});
      }catch(e){if(e instanceof OfficeError){complete=false;continue;}throw e;}
     }
     if(!complete){incomplete=true;continue;}
     for(const e of pending)apply(e,rule.style);
     continue;
    }
    if(rule.type===undefined||rule.type==='cellIs'){
     for(const e of matched){tick();const style=conditionalCellStyle([rule],e.row,e.column,e.value);if(style)apply(e,style);}
     continue;
    }
    // Unknown/stale values could change aggregate thresholds; do not invent a
    // partial scale, rank or duplicate frequency from the remaining cells.
    if(matched.some(e=>e.value===undefined)){incomplete=true;continue;}
    if(rule.type==='duplicateValues'||rule.type==='uniqueValues'){
     const counts=new Map<string,number>();
     for(const e of matched){tick();const key=keyOf(e.value!);if(key!==undefined)counts.set(key,(counts.get(key)??0)+1);}
     for(const e of matched){tick();const key=keyOf(e.value!);if(key!==undefined&&(rule.type==='duplicateValues'?(counts.get(key)??0)>1:counts.get(key)===1))apply(e,rule.style);}
     continue;
    }
    const numbers=matched.filter(e=>e.value?.kind==='number'),sorted=numbers.map(e=>(e.value as Extract<CalculatedValue,{kind:'number'}>).value).sort((a,b)=>{tick();return a-b;});
    if(!sorted.length)continue;
    if(rule.type==='top10'){
     const n=Math.min(sorted.length,rule.percent?Math.max(1,Math.ceil(sorted.length*rule.rank/100)):rule.rank),cut=sorted[rule.bottom?n-1:sorted.length-n]!;
     for(const e of numbers){const v=(e.value as Extract<CalculatedValue,{kind:'number'}>).value;if(rule.bottom?v<=cut:v>=cut)apply(e,rule.style);}
     continue;
    }
    if(!('thresholds'in rule))continue;
    const limits=rule.thresholds.map(t=>threshold(t,sorted));
    if(limits.some((v,i)=>!Number.isFinite(v)||i>0&&v<limits[i-1]!)){incomplete=true;continue;}
    for(const e of numbers){
     tick();const n=(e.value as Extract<CalculatedValue,{kind:'number'}>).value;
     if(rule.type==='colorScale'){
      const segment=limits.length===3&&n>=limits[1]!?1:0;
      const a=limits[segment]!,b=limits[segment+1]!;
      apply(e,{fill:mix(rule.colors[segment]!,rule.colors[segment+1]!,fraction(n,a,b))});
     }else if(rule.type==='dataBar'){
      const f=fraction(n,limits[0]!,limits[1]!);
      apply(e,{bar:{color:rule.color,fraction:(rule.minLength+(rule.maxLength-rule.minLength)*f)/100},...!rule.showValue?{hideValue:true}:{}});
     }else if(rule.type==='iconSet'){
      let index=0;
      for(let i=1;i<limits.length;i++)if(rule.thresholds[i]!.inclusive===false?n>limits[i]!:n>=limits[i]!)index=i;
      apply(e,{icon:{set:rule.iconSet,index:rule.reverse?limits.length-1-index:index},...!rule.showValue?{hideValue:true}:{}});
     }
    }
   }
  }
 }catch(e){if(!(e instanceof OfficeError))throw e;return {cells:new Map(),incomplete:true};}
 return {cells,incomplete};
}
