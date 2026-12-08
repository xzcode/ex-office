// SPDX-License-Identifier: MIT
import {assert} from '@office-ex/contracts';
import {appendTextHits,cloneData,replaceInlineMatches,slideTableCoverage,textReplacementCommand,validateTextSearch,validateTextReplacement,type DeepReadonly,type DocumentSnapshot,type DocumentTextHit,type ModelPath,type Shape,type SlideTableData,type TextSearchOptions,type TextReplacePlan} from '@office-ex/core';
import {setSlideTableCellText} from './index.js';

type TextOwner={shape:DeepReadonly<Shape>;path:ModelPath;slideId:string;location:number};
function owners(snapshot:DocumentSnapshot):TextOwner[]{
 assert(snapshot.document.kind==='slides','invalid','Expected presentation');
 const out:TextOwner[]=[];
 const visit=(shapes:readonly DeepReadonly<Shape>[],parent:ModelPath,slideId:string,location:number)=>{
  shapes.forEach((shape,i)=>{
   const path=[...parent,i];
   if(shape.type==='group')visit(shape.children,[...path,'children'],slideId,location);
   else if(shape.type==='text'||shape.type==='table')out.push({shape,path,slideId,location});
  });
 };
 snapshot.document.slides.forEach((s,i)=>visit(s.shapes,['slides',i,'shapes'],s.id,i+1));return out;
}
export function findPresentationText(snapshot:DocumentSnapshot,options:TextSearchOptions):DocumentTextHit[]{
 validateTextSearch(options);const hits:DocumentTextHit[]=[];
 for(const {shape,slideId,location}of owners(snapshot)){
  const owner={ownerId:shape.id,slideId,location};
  if(shape.type==='text')appendTextHits(hits,shape.runs.map(r=>r.text).join(''),options,owner,slideId+':'+shape.id);
  else if(shape.type==='table'){
   const coverage=slideTableCoverage(shape.table);
   for(const [r,row]of shape.table.cells.entries())for(const [c,text]of row.entries()){
    const covered=coverage.get(r+':'+c);if(covered&&(covered.row!==r||covered.column!==c))continue;
    appendTextHits(hits,text,options,{...owner,tableRow:r,tableColumn:c},slideId+':'+shape.id+':'+r+':'+c);
   }
  }
 }
 return hits;
}
export function replacePresentationText(snapshot:DocumentSnapshot,options:TextSearchOptions,replacement:string,idFactory:()=>string,targetKey?:string):TextReplacePlan{
 validateTextReplacement(replacement);
 const selected=findPresentationText(snapshot,options).filter(h=>targetKey===undefined||h.key===targetKey),groups=new Map<string,DocumentTextHit[]>();
 for(const h of selected){const list=groups.get(h.ownerId)??[];list.push(h);groups.set(h.ownerId,list);}
 const edits:{path:ModelPath;value:unknown}[]=[];let changed=0;
 for(const {shape,path}of owners(snapshot)){
  const hits=groups.get(shape.id);if(!hits?.length)continue;
  if(shape.type==='text'){
   const text=shape.runs.map(r=>r.text).join(''),matches=hits.filter(h=>text.slice(h.start,h.end)!==replacement);
   if(!matches.length)continue;
   edits.push({path:[...path,'runs'],value:replaceInlineMatches(shape.runs,matches,replacement,idFactory)});changed+=matches.length;
  }else if(shape.type==='table'){
   const table=cloneData(shape.table) as SlideTableData;
   // Work right-to-left in each cell, letting the existing rich-table
   // editor preserve unaffected runs and paragraph properties per edit.
   let n=0;
   for(const h of [...hits].reverse()){
    const r=h.tableRow!,c=h.tableColumn!,before=table.cells[r]![c]!;
    if(before.slice(h.start,h.end)===replacement)continue;
    setSlideTableCellText(table,r,c,before.slice(0,h.start)+replacement+before.slice(h.end));n++;
   }
   if(n){edits.push({path:[...path,'table'],value:table});changed+=n;}
  }
 }
 return textReplacementCommand(snapshot,'SLD-02',edits,changed);
}
