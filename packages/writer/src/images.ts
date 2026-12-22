// SPDX-License-Identifier: MIT
import {assert,assertId,EMU_PER_CSS_PIXEL} from '@office-ex/contracts';
import {patchCommand,validateImageResource,cloneData,assertParagraphRange,writerEffectiveStyle,type DocumentSnapshot,type DocumentCommand,type DeepReadonly,type WriterDocument,type ImageResource,type Paragraph,type Inline,type PatchOperation,type WriterPictureFloat} from '@office-ex/core';
import {locateParagraph,sliceWriterRuns,writerIdAllocator} from './paragraphs.js';
type ImageInline=Extract<Inline,{type:'image'}>;
function writer(s:DocumentSnapshot):DeepReadonly<WriterDocument>{assert(s.document.kind==='writer','invalid','Expected Writer document');return s.document;}
function locate(s:DocumentSnapshot,id:string){
  for(const section of writer(s).sections)for(const block of section.blocks){
    const paragraphs=block.type==='paragraph'?[block]:block.type==='table'?block.rows.flatMap(r=>r.cells.flatMap(c=>c.blocks.filter(b=>b.type==='paragraph'))):[];
    for(const p of paragraphs){
      if(p.type!=='paragraph')continue;
      const run=p.runs.findIndex(r=>r.id===id),image=p.runs[run];
      if(image?.type==='image')return {...locateParagraph(s,p.id),run,image};
    }
  }
  assert(false,'invalid','Inline image not found');
}
function geometry(maxWidth:number,maxHeight:number,width:number,height:number):void{
  assert(Number.isSafeInteger(width)&&Number.isSafeInteger(height)&&width>0&&height>0&&width<=maxWidth&&height<=maxHeight,'invalid','Image geometry exceeds usable paragraph area');
}
function prepare(s:DocumentSnapshot,resource:ImageResource,operationId:string,maxWidth:number,maxHeight:number){
  validateImageResource(resource);assertId(operationId);assert(operationId.length<=100,'invalid','Image operation ID too long');
  const scale=Math.min(1,maxWidth/(resource.pixelWidth*EMU_PER_CSS_PIXEL),maxHeight/(resource.pixelHeight*EMU_PER_CSS_PIXEL));
  const width=Math.max(1,Math.floor(resource.pixelWidth*EMU_PER_CSS_PIXEL*scale)),height=Math.max(1,Math.floor(resource.pixelHeight*EMU_PER_CSS_PIXEL*scale));
  geometry(maxWidth,maxHeight,width,height);
  const image:ImageInline={id:operationId+'-image',type:'image',resourceId:resource.id,width,height};
  const existing=writer(s).resources[resource.id];if(existing)validateImageResource(existing);
  const operations:PatchOperation[]=existing?[]:[{op:'set',path:['resources',resource.id],value:cloneData(resource)}];
  return {image,operations};
}
/** Existing image-paragraph command; intentionally separate from inline insert. */
export function insertImageAfter(s:DocumentSnapshot,paragraphId:string,resource:ImageResource,operationId:string):DocumentCommand{
  const p=locateParagraph(s,paragraphId),d=writer(s);
  const {image,operations}=prepare(s,resource,operationId,p.contentWidth,p.contentHeight);
  const block:Paragraph={id:operationId+'-p',type:'paragraph',...(d.defaultParagraphStyleId?{styleId:d.defaultParagraphStyleId}:{}),runs:[image]};
  return patchCommand(s,'WRT-03',[...operations,{op:'splice',path:p.parent,index:p.block+1,deleteCount:0,items:[block]}]);
}
/** Insert an atomic image at a caret or replace an explicitly selected range. */
export function insertImageAt(s:DocumentSnapshot,paragraphId:string,start:number,end:number,resource:ImageResource,operationId:string):DocumentCommand{
  const p=locateParagraph(s,paragraphId);assertParagraphRange(p.paragraph,start,end);
  const {image,operations}=prepare(s,resource,operationId,p.contentWidth,p.contentHeight);
  const allocate=writerIdAllocator(operationId+'-r'),used=new Set<string>();
  const left=sliceWriterRuns(p.runs,0,start,used,allocate),right=sliceWriterRuns(p.runs,end,p.text.length,used,allocate);
  return patchCommand(s,'WRT-03',[...operations,{op:'set',path:[...p.parent,p.block,'runs'],value:[...left,image,...right]}]);
}
/** Move a selected ordinary inline picture to a dedicated centered paragraph.
 * This is a native inline picture in its own paragraph, not a floating anchor.
 * Keep surrounding run identities, exact image bytes and unaffected paragraphs.
 * Refuse source/bookmark/numbering and cell cases whose layout semantics differ. */
export function moveWriterImageToOwnParagraph(s:DocumentSnapshot,id:string,operationId:string):{command:DocumentCommand;paragraphId:string}{
 const loc=locate(s,id),d=writer(s),p=loc.paragraph;
 assert(!loc.inCell&&!loc.image.nativeEmbeddedWorkbookId&&!p.nativeBookmarks&&!p.nativeMissingStyleId,'unsupported','Picture layout requires an ordinary body paragraph');
 assert(loc.runs.length>1,'invalid','Picture is already in its own paragraph');
 const originalStyle=writerEffectiveStyle(d,p);
 assert(!originalStyle.writerList?.numId&&!originalStyle.pageBreakBefore,'unsupported','Picture layout does not split numbered or page-break-before paragraphs');
 const allocate=writerIdAllocator(operationId),left=loc.runs.slice(0,loc.run).map(cloneData),right=loc.runs.slice(loc.run+1).map(cloneData);
 const ownImage=cloneData(loc.image) as ImageInline;delete ownImage.writerFloat;
 const imageId=allocate(),picture:Paragraph={id:imageId,type:'paragraph',...(d.defaultParagraphStyleId?{styleId:d.defaultParagraphStyleId}:{}),style:{alignment:'center'},runs:[ownImage]};
 const base=writerEffectiveStyle(d,picture);
 if(base.writerList?.numId)picture.style!.writerList={numId:0,level:0};
 if(base.pageBreakBefore)picture.style!.pageBreakBefore=false;
 if(base.outlineLevel!==undefined&&base.outlineLevel!==9)picture.style!.outlineLevel=9;
 const blocks:Paragraph[]=[];
 if(left.length)blocks.push({...cloneData(p),runs:left});
 blocks.push(picture);
 if(right.length)blocks.push({...cloneData(p),id:left.length?allocate():p.id,runs:right});
 // At the end of a non-final section a real paragraph remains the final block.
 return {command:patchCommand(s,'WRT-03',[{op:'splice',path:loc.parent,index:loc.block,deleteCount:1,items:blocks}]),paragraphId:imageId};
}
/** Convert to a real floating square-wrap anchor, or back to inline.
 * A bounded anchor is moved to the paragraph's first logical position;
 * surrounding text and picture resource/run identity are retained. */
export function writerPictureFloatBounds(s:DocumentSnapshot,id:string){const loc=locate(s,id);return {width:loc.contentWidth,height:loc.contentHeight};}
function floatGeometry(loc:ReturnType<typeof locate>,f:DeepReadonly<WriterPictureFloat>,width:number,height:number):void{
 const remaining=f.side==='left'?loc.contentWidth-f.x-width-f.gap:f.x-f.gap;
 assert(Number.isSafeInteger(f.x)&&Number.isSafeInteger(f.y)&&Number.isSafeInteger(f.gap)&&f.x>=0&&f.y>=0&&f.gap>=0&&f.gap<=72*12700&&f.x+width<=loc.contentWidth&&f.y+height<=loc.contentHeight-12700*24&&remaining>=12700*24,'invalid','Floating picture leaves insufficient text or page space');
}
export function setWriterImageFloat(s:DocumentSnapshot,id:string,placement:WriterPictureFloat|null):{command:DocumentCommand;paragraphId:string;offset:number}{
 const loc=locate(s,id),p=loc.paragraph;assert(!loc.image.nativeEmbeddedWorkbookId,'unsupported','Embedded workbook preview is immutable');
 const image=cloneData(loc.image) as ImageInline;
 if(placement===null){
  delete image.writerFloat;
  const offset=loc.runs.slice(0,loc.run).reduce((n,r)=>n+(r.type==='text'?r.text.length:1),0);
  return {command:patchCommand(s,'WRT-03',[{op:'set',path:[...loc.parent,loc.block,'runs',loc.run],value:image}]),paragraphId:p.id,offset};
 }
 assert(!loc.inCell&&!p.nativeBookmarks&&!p.nativeMissingStyleId,'unsupported','Floating picture requires an ordinary body paragraph');
 const style=writerEffectiveStyle(writer(s),p);
 assert(!style.writerList?.numId&&style.paragraphDirection!=='rtl'&&!style.indent&&!style.rightIndent&&!style.firstLineIndent,'unsupported','Floating picture requires an unindented non-list LTR paragraph');
 assert(placement.side==='left'||placement.side==='right','invalid','Invalid picture wrap side');
 assert(!loc.runs.some(r=>r.id!==id&&r.type==='image'&&r.writerFloat),'unsupported','Only one floating picture per paragraph is supported');
 floatGeometry(loc,placement,image.width,image.height);
 image.writerFloat=cloneData(placement);
 const runs=[image,...loc.runs.filter(r=>r.id!==id).map(cloneData)];
 return {command:patchCommand(s,'WRT-03',[{op:'set',path:[...loc.parent,loc.block,'runs'],value:runs}]),paragraphId:p.id,offset:0};
}
export function resizeInlineImage(s:DocumentSnapshot,id:string,width:number):DocumentCommand{
  const loc=locate(s,id);assert(!loc.image.nativeEmbeddedWorkbookId,'unsupported','Embedded workbook preview is immutable');const r=writer(s).resources[loc.image.resourceId];validateImageResource(r);
  const height=Math.max(1,Math.round(width*r.pixelHeight/r.pixelWidth));geometry(loc.contentWidth,loc.contentHeight,width,height);if(loc.image.writerFloat)floatGeometry(loc,loc.image.writerFloat,width,height);
  return patchCommand(s,'WRT-03',[{op:'set',path:[...loc.parent,loc.block,'runs',loc.run],value:{...loc.image,width,height}}]);
}
export function removeInlineImage(s:DocumentSnapshot,id:string):DocumentCommand{
  const loc=locate(s,id);assert(!loc.image.nativeEmbeddedWorkbookId,'unsupported','Embedded workbook preview is immutable');
  // Keep original resource bytes. Undo may still refer to them.
  if(loc.runs.length===1&&loc.siblings.length>1&&!loc.inCell)
    return patchCommand(s,'WRT-03',[{op:'splice',path:loc.parent,index:loc.block,deleteCount:1,items:[]}]);
  const runs=loc.runs.filter(r=>r.id!==id).map(r=>cloneData(r));
  if(!runs.length)runs.push({id:loc.image.id,type:'text',text:''});
  return patchCommand(s,'WRT-03',[{op:'set',path:[...loc.parent,loc.block,'runs'],value:runs}]);
}

/** Height control and reset/fit actions retain natural proportions and
 * original image bytes. Embedded workbook previews remain immutable. */
export function resizeInlineImageHeight(s:DocumentSnapshot,id:string,height:number):DocumentCommand{
 const loc=locate(s,id);assert(!loc.image.nativeEmbeddedWorkbookId,'unsupported','Embedded workbook preview is immutable');
 const r=writer(s).resources[loc.image.resourceId];validateImageResource(r);
 const width=Math.max(1,Math.round(height*r.pixelWidth/r.pixelHeight));geometry(loc.contentWidth,loc.contentHeight,width,height);if(loc.image.writerFloat)floatGeometry(loc,loc.image.writerFloat,width,height);
 return patchCommand(s,'WRT-03',[{op:'set',path:[...loc.parent,loc.block,'runs',loc.run],value:{...loc.image,width,height}}]);
}
export function fitWriterImage(s:DocumentSnapshot,id:string,mode:'fit'|'original'):DocumentCommand{
 const loc=locate(s,id);assert(!loc.image.nativeEmbeddedWorkbookId,'unsupported','Embedded workbook preview is immutable');
 assert(mode==='fit'||mode==='original','invalid','Unknown image size mode');
 const r=writer(s).resources[loc.image.resourceId];validateImageResource(r);
 const naturalWidth=r.pixelWidth*EMU_PER_CSS_PIXEL,naturalHeight=r.pixelHeight*EMU_PER_CSS_PIXEL;
 const model=writer(s),style=writerEffectiveStyle(model,loc.paragraph);
 // Leave room for paragraph indents, cell padding and line-box overhead.
 // A height-limited picture must not itself consume an entire usable page.
 const table=loc.inCell?model.sections[loc.section]!.blocks[Number(loc.parent[3])]:undefined;
 const verticalPadding=table?.type==='table'?(table.cellPadding?.top??38100)+(table.cellPadding?.bottom??38100):0;
 const border=style.paragraphBottomBorder;
 const availableHeight=loc.contentHeight-verticalPadding-(style.spaceBefore??0)-(style.spaceAfter??0)-(border?border.space+border.width:0);
 let maxWidth=loc.contentWidth-Math.max(0,style.indent??0)-(style.rightIndent??0)-Math.max(0,style.firstLineIndent??0);
 let maxHeight=Math.floor(availableHeight/Math.max(1,(style.lineMultiple??240)/240)-(style.fontSize??152400)*.4-EMU_PER_CSS_PIXEL);
 const f=loc.image.writerFloat;if(f){maxWidth=Math.min(maxWidth,loc.contentWidth-f.x-(f.side==='left'?f.gap+24*12700:0));maxHeight=Math.min(maxHeight,loc.contentHeight-f.y-24*12700);}
 assert(maxWidth>0&&maxHeight>0,'invalid','No usable image area in paragraph');
 const scale=Math.min(mode==='original'?1:Number.POSITIVE_INFINITY,maxWidth/naturalWidth,maxHeight/naturalHeight);
 const width=Math.max(1,Math.floor(naturalWidth*scale)),height=Math.max(1,Math.floor(naturalHeight*scale));
 geometry(loc.contentWidth,loc.contentHeight,width,height);if(loc.image.writerFloat)floatGeometry(loc,loc.image.writerFloat,width,height);
 return patchCommand(s,'WRT-03',[{op:'set',path:[...loc.parent,loc.block,'runs',loc.run],value:{...loc.image,width,height}}]);
}
