// SPDX-License-Identifier: MIT
/** Word-style range editing. The immutable model remains the only source of
 * truth; every formatting/case operation is one validated undo transaction. */
import {assert,graphemeBoundaries} from '@office-ex/contracts';
import {cloneData,inlineText,patchCommand,projectParagraph,validateTextStyle,validateWriterAuthoredStyle,WRITER_AUTHORED_CHAR_KEYS,WRITER_AUTHORED_PARA_KEYS,writerEffectiveStyle,resolveTextStyle,type NamedStyle,type DeepReadonly,type DocumentCommand,type DocumentSnapshot,type Inline,type ModelPath,type Paragraph,type PatchOperation,type TextStyle,type WriterBlock} from '@office-ex/core';
import {locateParagraph,nonEmpty,templateAt,writerIdAllocator,setParagraphMetrics} from './paragraphs.js';
import {resolveWriterRange,type WriterRange} from './ranges.js';

const CHARACTER_KEYS:readonly (keyof TextStyle)[]=['fontFamily','fontAscii','fontHighAnsi','fontEastAsia','fontComplex','fontSize','complexFontSize','bold','italic','underline','color','characterSpacing','kerningThreshold','writerStrike','writerShading','writerHighlight','writerVerticalAlign','writerUnderlineStyle'];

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

/** Capture the common visual character format of the first selected text.
 * Language, paragraph properties, content and named style identity are not
 * copied. Materialize absent booleans as false so the brush also clears them. */
export function copyWriterTextFormat(snapshot:DocumentSnapshot,range:WriterRange,legacy=false):TextStyle{
 assert(snapshot.document.kind==='writer','invalid','Expected Writer');
 const model=snapshot.document,r=resolveWriterRange(snapshot,range);
 for(const segment of r.segments){
  if(segment.start===segment.end)continue;
  const base=writerEffectiveStyle(model,segment.paragraph);let at=0;
  for(const run of segment.paragraph.runs){
   const end=at+inlineText(run).length;
   if(run.type==='text'&&run.text.length&&at<segment.end&&end>segment.start){
    const source=resolveTextStyle(base,model.styles,run.styleId?[run.styleId]:[],run.style??{}).style;
    const format:TextStyle={fontFamily:source.fontFamily??source.fontAscii??source.fontHighAnsi??'Arial',fontSize:source.fontSize??152400,bold:!!source.bold,italic:!!source.italic,underline:!!source.underline,color:cloneData(source.color??{kind:'rgba',red:0,green:0,blue:0,alpha:255})};
    if(!legacy){
     for(const key of ['fontAscii','fontHighAnsi','fontEastAsia','fontComplex'] as const)format[key]=source[key]??format.fontFamily!;
     format.complexFontSize=source.complexFontSize??format.fontSize!;
     format.writerStrike=!!source.writerStrike;format.writerHighlight=source.writerHighlight??'none';format.writerShading=cloneData(source.writerShading??null);format.writerVerticalAlign=source.writerVerticalAlign??'baseline';
     format.characterSpacing=source.characterSpacing??0;format.kerningThreshold=source.kerningThreshold??0;
     if(format.underline&&source.writerUnderlineStyle)format.writerUnderlineStyle=source.writerUnderlineStyle;
    }
    validateTextStyle(format);return format;
   }
   at=end;
  }
 }
 assert(false,'invalid','Select text to copy its format');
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
export function setWriterParagraphFormatting(snapshot:DocumentSnapshot,range:WriterRange,patch:Pick<TextStyle,'alignment'|'lineMultiple'|'lineHeight'|'minLineHeight'|'indent'|'rightIndent'|'firstLineIndent'|'spaceBefore'|'spaceAfter'>):DocumentCommand{
 validateTextStyle(patch);assert(Object.keys(patch).length>0&&Object.keys(patch).every(k=>['alignment','lineMultiple','lineHeight','minLineHeight','indent','rightIndent','firstLineIndent','spaceBefore','spaceAfter'].includes(k)),'invalid','Unexpected paragraph format');
 for(const key of ['lineHeight','minLineHeight'] as const)if(patch[key]!==undefined)assert(patch[key]!>0&&patch[key]!<=31680*635&&patch[key]!%635===0,'invalid','Line spacing requires positive whole twips');
 const {segments}=resolveWriterRange(snapshot,range),operations:PatchOperation[]=[];
 for(const [i,s]of segments.entries()){
  if(i>0&&s.end===0)continue; // selection ending at next paragraph's first caret
  const p=locateParagraph(snapshot,s.paragraphId),style={...cloneData(p.paragraph.style??{})};
  if(patch.lineMultiple!==undefined||patch.lineHeight!==undefined||patch.minLineHeight!==undefined){delete style.lineHeight;delete style.lineMultiple;delete style.minLineHeight;}
  Object.assign(style,cloneData(patch));
  operations.push({op:'set',path:[...p.parent,p.block,'style'],value:style});
 }
 return patchCommand(snapshot,'WRT-03',operations);
}
/** Set the existing paragraph metrics on the selected paragraph range in one transaction.
 * A selection ending at the next paragraph start excludes that paragraph. */
export function setWriterParagraphMetrics(snapshot:DocumentSnapshot,range:WriterRange,metrics:Parameters<typeof setParagraphMetrics>[2]):DocumentCommand{
 const {segments}=resolveWriterRange(snapshot,range),operations:PatchOperation[]=[];
 for(const [i,segment] of segments.entries()){
  if(i>0&&segment.end===0)continue;
  const command=setParagraphMetrics(snapshot,segment.paragraphId,metrics);
  assert(command.type==='model.patch','internal','Expected paragraph metrics patch');
  operations.push(...command.payload.operations);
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

/** Top-level body outline, using the actual inherited/direct Word outline
 * level. Table-cell paragraphs and running stories are deliberately omitted. */
export interface WriterHeading {paragraphId:string;sectionId:string;level:number;text:string}
export function writerOutline(snapshot:DocumentSnapshot):WriterHeading[]{
 assert(snapshot.document.kind==='writer','invalid','Expected Writer');
 const model=snapshot.document,headings:WriterHeading[]=[];
 for(const section of model.sections)for(const p of section.blocks){
  if(p.type!=='paragraph')continue;
  const level=writerEffectiveStyle(model,p).outlineLevel??9;
  if(level<9)headings.push({paragraphId:p.id,sectionId:section.id,level:level+1,text:projectParagraph(p).replace(/\uFFFC/g,'').trim()});
 }
 return headings;
}
function selectedParagraphs(snapshot:DocumentSnapshot,range:WriterRange){
 return resolveWriterRange(snapshot,range).segments.filter((s,i)=>i===0||s.end!==0).map(s=>locateParagraph(snapshot,s.paragraphId));
}
/** Set semantic heading level without guessing a source named style or
 * changing the user's font. Level 9 explicitly returns to body text. */
export function setWriterOutlineLevel(snapshot:DocumentSnapshot,range:WriterRange,level:number):DocumentCommand{
 assert(Number.isInteger(level)&&level>=0&&level<=9,'invalid','Invalid outline level');
 const operations:PatchOperation[]=[];
 for(const p of selectedParagraphs(snapshot,range)){
  assert(!p.inCell,'unsupported','Heading outline excludes table cells');
  operations.push({op:'set',path:[...p.parent,p.block,'style'],value:{...cloneData(p.paragraph.style??{}),outlineLevel:level}});
 }
 return patchCommand(snapshot,'WRT-03',operations);
}
/** Create a reusable native style from the first selected run and paragraph.
 * The first selected paragraph supplies paragraph properties; mixed formatting
 * is not collapsed or changed. Direct-only decorations stay direct. */
function captureWriterStyle(snapshot:DocumentSnapshot,range:WriterRange,id:string,name:string,kind:'paragraph'|'character'):NamedStyle{
 assert(snapshot.document.kind==='writer','invalid','Expected Writer');
 const model=snapshot.document,r=resolveWriterRange(snapshot,range),p=r.first.paragraph;
 assert(kind==='paragraph'||kind==='character','invalid','Invalid style kind');
 assert(!Object.values(model.styles).some(s=>s.id!==id&&s.name.normalize('NFC').toLowerCase()===name.trim().normalize('NFC').toLowerCase()),'conflict','Style name already exists');
 const paragraph=writerEffectiveStyle(model,p);
 let run=templateAt(p.runs,r.start);
 if(r.segments[0]!.start<r.segments[0]!.end){let at=0;for(const candidate of p.runs){const end=at+inlineText(candidate).length;if(candidate.type==='text'&&at<r.segments[0]!.end&&end>r.start){run=candidate;break;}at=end;}}
 const effective=resolveTextStyle(paragraph,model.styles,run?.styleId?[run.styleId]:[],run?.style??{}).style;
 const properties:TextStyle={};
 for(const key of WRITER_AUTHORED_CHAR_KEYS)if(effective[key]!==undefined)Object.assign(properties,{[key]:cloneData(effective[key])});
 if(kind==='paragraph')for(const key of WRITER_AUTHORED_PARA_KEYS)if(paragraph[key]!==undefined)Object.assign(properties,{[key]:cloneData(paragraph[key])});
 const base=kind==='paragraph'?model.defaultTextStyle:paragraph;
 const toggles=(['bold','italic'] as const).filter(k=>Boolean(effective[k])!==Boolean(base[k]));
 const style:NamedStyle={id,name:name.trim(),kind,properties,...(toggles.length?{toggles}:{}),writerCustom:true};
 validateWriterAuthoredStyle(style);
 return style;
}
export function createWriterStyleFromSelection(snapshot:DocumentSnapshot,range:WriterRange,id:string,name:string,kind:'paragraph'|'character'):DocumentCommand{
 assert(snapshot.document.kind==='writer','invalid','Expected Writer');
 assert(!Object.hasOwn(snapshot.document.styles,id),'conflict','Style identity already exists');
 assert(Object.keys(snapshot.document.styles).length<2048,'limit','Style count limit');
 return patchCommand(snapshot,'MOD-01',[{op:'set',path:['styles',id],value:captureWriterStyle(snapshot,range,id,name,kind)}]);
}
function managedStyle(snapshot:DocumentSnapshot,id:string):DeepReadonly<NamedStyle>{
 assert(snapshot.document.kind==='writer','invalid','Expected Writer');
 const style=Object.hasOwn(snapshot.document.styles,id)?snapshot.document.styles[id]:undefined;
 assert(style?.writerCustom===true&&snapshot.document.defaultParagraphStyleId!==id,'unsupported','Only verified EX custom styles can be managed');
 assert(!Object.values(snapshot.document.styles).some(s=>s.basedOn===id),'unsupported','Style has dependent definitions');
 validateWriterAuthoredStyle(style);
 return style;
}
export function renameWriterCustomStyle(snapshot:DocumentSnapshot,id:string,name:string):DocumentCommand{
 const style=managedStyle(snapshot,id);
 assert(!Object.values(snapshot.document.styles).some(s=>s.id!==id&&s.name.normalize('NFC').toLowerCase()===name.trim().normalize('NFC').toLowerCase()),'conflict','Style name already exists');
 const next={...cloneData(style),name:name.trim()};validateWriterAuthoredStyle(next);
 return patchCommand(snapshot,'MOD-01',[{op:'set',path:['styles',id],value:next}]);
}
export function updateWriterCustomStyle(snapshot:DocumentSnapshot,range:WriterRange,id:string):DocumentCommand{
 const style=managedStyle(snapshot,id);
 return patchCommand(snapshot,'MOD-01',[{op:'set',path:['styles',id],value:captureWriterStyle(snapshot,range,id,style.name,style.kind!)}]);
}
export function writerCustomStyleUsed(snapshot:DocumentSnapshot,id:string):boolean{
 if(snapshot.document.kind!=='writer')return true;
 const d=snapshot.document;
 if(d.defaultParagraphStyleId===id||Object.values(d.styles).some(s=>s.basedOn===id))return true;
 const visit=(blocks:readonly DeepReadonly<WriterBlock>[]):boolean=>blocks.some(b=>b.type==='paragraph'?(b.styleId===id||b.nativeMissingStyleId===id||b.runs.some(r=>r.type==='text'&&r.styleId===id)):b.type==='table'&&b.rows.some(row=>row.cells.some(c=>visit(c.blocks))));
 return d.sections.some(s=>visit(s.blocks))||Object.values(d.pageStories??{}).some(s=>s.styleId===id||s.additionalParagraphs?.some(p=>p.styleId===id));
}
export function deleteWriterCustomStyle(snapshot:DocumentSnapshot,id:string):DocumentCommand{
 managedStyle(snapshot,id);assert(!writerCustomStyleUsed(snapshot,id),'conflict','Cannot delete a style in use');
 return patchCommand(snapshot,'MOD-01',[{op:'delete',path:['styles',id]}]);
}
/** Apply existing source styles only, never modify native style definitions.
 * The optional reset removes direct paragraph overrides, not inline styling. */
export function applyWriterParagraphStyle(snapshot:DocumentSnapshot,range:WriterRange,styleId:string,resetDirect=false):DocumentCommand{
 assert(snapshot.document.kind==='writer','invalid','Expected Writer');
 assert(Object.hasOwn(snapshot.document.styles,styleId)&&snapshot.document.styles[styleId]?.kind==='paragraph','invalid','Expected an existing paragraph style');
 const operations:PatchOperation[]=[];
 for(const p of selectedParagraphs(snapshot,range)){
  const path=[...p.parent,p.block];
  operations.push({op:'set',path:[...path,'styleId'],value:styleId});
  if(p.paragraph.nativeMissingStyleId!==undefined)operations.push({op:'delete',path:[...path,'nativeMissingStyleId']});
  if(resetDirect&&p.paragraph.style!==undefined)operations.push({op:'delete',path:[...path,'style']});
 }
 return patchCommand(snapshot,'WRT-03',operations);
}
/** Font-size steps apply per run's effective size, preserving mixed sizes. */
const FONT_STEPS=[1,2,3,4,5,6,7,8,9,10,11,12,14,16,18,20,22,24,26,28,36,48,72,80,96,120,144,200,300,400,600,800,1000,1200,1638];
export function stepWriterFontSize(snapshot:DocumentSnapshot,range:WriterRange,direction:'grow'|'shrink',operationId:string):DocumentCommand{
 assert(snapshot.document.kind==='writer','invalid','Expected Writer');
 assert(direction==='grow'||direction==='shrink','invalid','Invalid font step');
 const model=snapshot.document,allocate=writerIdAllocator(operationId),operations:PatchOperation[]=[];
 for(const s of resolveWriterRange(snapshot,range).segments){
  if(s.start===s.end)continue;
  const p=locateParagraph(snapshot,s.paragraphId),base=writerEffectiveStyle(model,p.paragraph),{left,middle,right}=partitionRuns(p.runs,s.start,s.end,allocate);
  let changed=false;
  for(const r of middle)if(r.type==='text'&&r.text){
   const current=resolveTextStyle(base,model.styles,r.styleId?[r.styleId]:[],r.style??{}).style.fontSize??152400;
   const pt=current/12700,next=(direction==='grow'?FONT_STEPS.find(n=>n>pt):[...FONT_STEPS].reverse().find(n=>n<pt))??pt;
   if(next!==pt){r.style={...r.style,fontSize:next*12700};changed=true;}
  }
  if(changed)operations.push({op:'set',path:[...p.parent,p.block,'runs'],value:[...left,...middle,...right]});
 }
 return patchCommand(snapshot,'WRT-03',operations);
}
