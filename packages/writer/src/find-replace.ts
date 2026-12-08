// SPDX-License-Identifier: MIT
import {assert} from '@office-ex/contracts';
import {appendTextHits,projectParagraph,replaceInlineMatches,textReplacementCommand,validateTextReplacement,validateTextSearch,type DocumentSnapshot,type DocumentTextHit,type TextSearchOptions,type TextReplacePlan,type DeepReadonly,type WriterBlock,type Paragraph,type ModelPath} from '@office-ex/core';

function paragraphs(snapshot:DocumentSnapshot){
 assert(snapshot.document.kind==='writer','invalid','Expected Writer document');
 const list:{paragraph:DeepReadonly<Paragraph>;path:ModelPath;location:number}[]=[];
 const visit=(blocks:readonly DeepReadonly<WriterBlock>[],parent:ModelPath,section:number)=>{
  for(const [index,b]of blocks.entries()){
   const path=[...parent,index];
   if(b.type==='paragraph')list.push({paragraph:b,path,location:section+1});
   else if(b.type==='table')for(const [r,row]of b.rows.entries())for(const [c,cell]of row.cells.entries())if(!cell.coveredBy)visit(cell.blocks,[...path,'rows',r,'cells',c,'blocks'],section);
  }
 };
 snapshot.document.sections.forEach((s,i)=>visit(s.blocks,['sections',i,'blocks'],i));return list;
}
export function findWriterText(snapshot:DocumentSnapshot,options:TextSearchOptions):DocumentTextHit[]{
 validateTextSearch(options);const hits:DocumentTextHit[]=[];
 for(const {paragraph,location}of paragraphs(snapshot))appendTextHits(hits,projectParagraph(paragraph),options,{ownerId:paragraph.id,location},paragraph.id);
 return hits;
}
export function replaceWriterText(snapshot:DocumentSnapshot,options:TextSearchOptions,replacement:string,idFactory:()=>string,targetKey?:string):TextReplacePlan{
 validateTextReplacement(replacement);
 const selected=findWriterText(snapshot,options).filter(h=>targetKey===undefined||h.key===targetKey);
 const byOwner=new Map<string,DocumentTextHit[]>();
 for(const h of selected){const list=byOwner.get(h.ownerId)??[];list.push(h);byOwner.set(h.ownerId,list);}
 const edits:{path:ModelPath;value:unknown}[]=[];let changed=0;
 for(const {paragraph,path}of paragraphs(snapshot)){
  const text=projectParagraph(paragraph),matches=(byOwner.get(paragraph.id)??[]).filter(h=>text.slice(h.start,h.end)!==replacement);
  if(!matches.length)continue;
  const runs=replaceInlineMatches(paragraph.runs,matches,replacement,idFactory);
  edits.push({path:[...path,'runs'],value:runs});changed+=matches.length;
 }
 return textReplacementCommand(snapshot,'WRT-03',edits,changed);
}
