// SPDX-License-Identifier: MIT
/** Word-style range editing. The immutable model remains the only source of
 * truth; every formatting/case operation is one validated undo transaction. */
import {assert,graphemeBoundaries} from '@office-ex/contracts';
import {cloneData,inlineText,patchCommand,projectParagraph,validateTextStyle,type DeepReadonly,type DocumentCommand,type DocumentSnapshot,type Inline,type ModelPath,type Paragraph,type PatchOperation,type TextStyle,type WriterBlock} from '@office-ex/core';
import {locateParagraph,nonEmpty,templateAt,writerIdAllocator} from './paragraphs.js';
import {resolveWriterRange,type WriterRange} from './ranges.js';

const CHARACTER_KEYS:readonly (keyof TextStyle)[]=['fontFamily','fontAscii','fontHighAnsi','fontEastAsia','fontComplex','fontSize','complexFontSize','bold','italic','underline','color','characterSpacing','kerningThreshold','writerStrike','writerShading'];

/** Partition once, retaining zero-length runs and all atomic objects. The
 * selected text's grapheme-safe boundaries were already validated. */
function partitionRuns(runs:readonly DeepReadonly<Inline>[],start:number,end:number,allocate:()=>string):{left:Inline[];middle:Inline[];right:Inline[]}{
 const left:Inline[]=[],middle:Inline[]=[],right:Inline[]=[];let offset=0;
 for(const run of runs){
  const next=offset+inlineText(run).length;
  if(next<=start)left.push(cloneData(run));
  else if(offset>=end)right.push(cloneData(run));
  else if(run.type!=='text')middle.push(cloneData(run));
  else if(!run.text.length)middle.push(cloneData(run));
  else{
   let first=true;
   for(const [a,b,target] of [[offset,Math.min(start,next),left],[Math.max(start,offset),Math.min(end,next),middle],[Math.max(end,offset),next,right]] as const){
    if(a<b){target.push({...cloneData(run),id:first?run.id:allocate(),text:run.text.slice(a-offset,b-offset)});first=false;}
   }
  }
  offset=next;
 }
 return {left,middle,right};
}

/** Remove selected character overrides, including character-style association.
 * Paragraph styles/properties and inline object identities are retained. */
export function clearWriterCharacterFormatting(snapshot:DocumentSnapshot,range:WriterRange,operationId:string):DocumentCommand{
 const resolved=resolveWriterRange(snapshot,range),allocate=writerIdAllocator(operationId),operations:PatchOperation[]=[];
 for(const segment of resolved.segments){
  if(segment.start===segment.end)continue;
  const p=locateParagraph(snapshot,segment.paragraphId);
  let offset=0,changed=false;
  for(const r of p.runs){
   const end=offset+inlineText(r).length;
   if(r.type==='text'&&offset<segment.end&&end>segment.start&&(r.styleId||CHARACTER_KEYS.some(k=>r.style?.[k]!==undefined)))changed=true;
   offset=end;
  }
  if(!changed)continue;
  const {left,middle,right}=partitionRuns(p.runs,segment.start,segment.end,allocate);
  for(const run of middle)if(run.type==='text'&&run.text.length){
   delete run.styleId;
   if(run.style){for(const key of CHARACTER_KEYS)delete run.style[key];if(!Object.keys(run.style).length)delete run.style;}
  }
  operations.push({op:'set',path:[...p.parent,p.block,'runs'],value:nonEmpty([...left,...middle,...right],templateAt(p.runs,segment.start),allocate)});
 }
 return patchCommand(snapshot,'WRT-03',operations);
}

export type WriterCaseMode='lower'|'upper'|'title'|'sentence'|'toggle';
const cased=/\p{Cased}/u;
const words=new Intl.Segmenter('und',{granularity:'word'}),sentences=new Intl.Segmenter('und',{granularity:'sentence'});
function casePieces(text:string,mode:WriterCaseMode):{start:number;end:number;text:string}[]{
 const bounds=graphemeBoundaries(text),lower=text.toLowerCase(),upper=text.toUpperCase();
 let at=0;const initials=new Set<number>();
 if(mode==='title'||mode==='sentence'){
  for(const item of (mode==='title'?words:sentences).segment(text)){
   if(mode==='title'&&!item.isWordLike)continue;
   const first=cased.exec(item.segment);if(first)initials.add(item.index+first.index);
  }
  // ICU intentionally avoids breaking before lowercase letters after a
  // period. An explicit sentence-case command should also fix the common
  // mistyped lowercase sentence start after terminal punctuation.
  if(mode==='sentence')for(const m of text.matchAll(/[.!?…。！？]+["'”’\)\]]*\s+([^\p{L}\p{N}\r\n]*)(\p{Cased})/gu))initials.add(m.index!+m[0].length-m[2]!.length);
 }
 const result:{start:number;end:number;text:string}[]=[];
 for(let i=0;i<bounds.length-1;i++){
  const start=bounds[i]!,end=bounds[i+1]!,value=text.slice(start,end);
  const simple=mode==='upper'?value.toUpperCase():value.toLowerCase();
  const source=mode==='upper'?upper:lower;
  let mapped=source.slice(at,at+simple.length);at+=simple.length;
  // Default Unicode contextual casing (e.g. Greek final sigma) is calculated
  // on the complete text group, then redistributed to original styled runs.
  if(mode==='toggle')mapped=value===value.toUpperCase()?mapped:value.toUpperCase();
  else if(mode==='title'||mode==='sentence'){
   for(let j=start;j<end;j++)if(initials.has(j)){mapped=mapped.toUpperCase();break;}
  }
  result.push({start,end,text:mapped});
 }
 assert(at===(mode==='upper'?upper:lower).length,'unsupported','Case mapping cannot be assigned safely to styled ranges');
 return result;
}
function convertRuns(runs:Inline[],mode:WriterCaseMode):void{
 for(let start=0;start<runs.length;){
  if(runs[start]!.type!=='text'){start++;continue;}
  let end=start;while(end<runs.length&&runs[end]!.type==='text')end++;
  const group=runs.slice(start,end).filter(r=>r.type==='text'),text=group.map(r=>r.text).join('');
  const positions=[0];for(const r of group)positions.push(positions.at(-1)!+r.text.length);
  const values=group.map(()=>''),pieces=casePieces(text,mode);let ri=0;
  for(const piece of pieces){
   while(ri<group.length-1&&positions[ri+1]!<=piece.start)ri++;
   const original=text.slice(piece.start,piece.end);
   if(piece.end<=positions[ri+1]!)values[ri]+=piece.text;
   else{
    // A grapheme can span differently styled runs. Preserve those exact
    // boundaries when a same-length mapping is safe; never split a surrogate
    // or silently discard formatting on a length-changing cross-run cluster.
    assert(piece.text===original||piece.text.length===original.length,'unsupported','Case conversion crosses a differently styled grapheme');
    let r=ri;
    while(r<group.length&&positions[r]!<piece.end){
     const a=Math.max(piece.start,positions[r]!),b=Math.min(piece.end,positions[r+1]!);
     if(a<b){const part=piece.text.slice(a-piece.start,b-piece.start);assert(!/^[\uDC00-\uDFFF]|[\uD800-\uDBFF]$/.test(part),'unsupported','Case mapping splits a Unicode character');values[r]+=part;}
     r++;
    }
   }
  }
  group.forEach((r,i)=>{r.text=values[i]!;});start=end;
 }
}
export function changeWriterCase(snapshot:DocumentSnapshot,range:WriterRange,mode:WriterCaseMode,operationId:string):{command:DocumentCommand;range:WriterRange}{
 assert(['lower','upper','title','sentence','toggle'].includes(mode),'invalid','Unknown case mode');
 const resolved=resolveWriterRange(snapshot,range),allocate=writerIdAllocator(operationId),operations:PatchOperation[]=[],newEnds=new Map<string,{old:number;next:number}>();
 for(const segment of resolved.segments){
  if(segment.start===segment.end)continue;
  const p=locateParagraph(snapshot,segment.paragraphId),{left,middle,right}=partitionRuns(p.runs,segment.start,segment.end,allocate);
  const old=middle.map(inlineText).join('');convertRuns(middle,mode);const next=middle.map(inlineText).join('');
  if(next===old)continue;
  newEnds.set(p.paragraph.id,{old:segment.end,next:segment.start+next.length});
  operations.push({op:'set',path:[...p.parent,p.block,'runs'],value:nonEmpty([...left,...middle,...right],templateAt(p.runs,segment.start),allocate)});
 }
 const update=(point:WriterRange['anchor'])=>{const boundary=newEnds.get(point.paragraphId);return boundary&&point.offset===boundary.old?{...point,offset:boundary.next}:point;};
 return {command:patchCommand(snapshot,'WRT-03',operations),range:{anchor:update(range.anchor),focus:update(range.focus)}};
}

/** Apply common paragraph settings across the selected paragraphs, not just
 * the paragraph containing the active caret. A caret-only range is valid. */
export function setWriterParagraphFormatting(snapshot:DocumentSnapshot,range:WriterRange,patch:Pick<TextStyle,'alignment'|'lineMultiple'>):DocumentCommand{
 validateTextStyle(patch);assert(Object.keys(patch).length>0&&Object.keys(patch).every(k=>k==='alignment'||k==='lineMultiple'),'invalid','Unexpected paragraph format');
 const {segments}=resolveWriterRange(snapshot,range),operations:PatchOperation[]=[];
 for(const [i,s]of segments.entries()){
  if(i>0&&s.end===0)continue; // selection ending at next paragraph's first caret
  const p=locateParagraph(snapshot,s.paragraphId),style={...cloneData(p.paragraph.style??{}),...cloneData(patch)};
  if(patch.lineMultiple!==undefined){delete style.lineHeight;delete style.minLineHeight;}
  operations.push({op:'set',path:[...p.parent,p.block,'style'],value:style});
 }
 return patchCommand(snapshot,'WRT-03',operations);
}
export interface WriterStatistics{words:number;characters:number;charactersNoSpaces:number;paragraphs:number}
const graphemes=new Intl.Segmenter('und',{granularity:'grapheme'}),paragraphStatistics=new WeakMap<object,WriterStatistics>();
/** Body and owning table cells only; objects and paragraph separators do not
 * count as characters. ICU word/grapheme counts are not a Word parity claim. */
export function writerStatistics(snapshot:DocumentSnapshot,range?:WriterRange):WriterStatistics{
 assert(snapshot.document.kind==='writer','invalid','Expected Writer');
 const empty=():WriterStatistics=>({words:0,characters:0,charactersNoSpaces:0,paragraphs:0});
 const result=empty();
 function count(text:string){
  const stats=empty();stats.paragraphs=1;
  for(const word of words.segment(text.replace(/\uFFFC/g,' ')))if(word.isWordLike)stats.words++;
  for(const char of graphemes.segment(text)){if(/[\uFFFC\r\n]/u.test(char.segment))continue;stats.characters++;if(!/^\s+$/u.test(char.segment))stats.charactersNoSpaces++;}
  return stats;
 }
 function add(stats:WriterStatistics){for(const k of Object.keys(stats) as (keyof WriterStatistics)[])result[k]+=stats[k];}
 if(range){
  for(const s of resolveWriterRange(snapshot,range).segments)if(s.end>s.start)add(count(projectParagraph(s.paragraph).slice(s.start,s.end)));
 }else{
  const visit=(blocks:readonly DeepReadonly<WriterBlock>[])=>{for(const p of blocks){if(p.type==='paragraph'){
   let cached=paragraphStatistics.get(p);if(!cached){cached=count(projectParagraph(p));if(Object.isFrozen(p))paragraphStatistics.set(p,cached);}add(cached);
  }else if(p.type==='table')for(const row of p.rows)for(const cell of row.cells)if(!cell.coveredBy)visit(cell.blocks);}};
  for(const section of snapshot.document.sections)visit(section.blocks);
 }
 return result;
}
