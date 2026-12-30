// SPDX-License-Identifier: MIT
/** Logical inline paging and command ranking shared by all three ribbons. */
export function nextRibbonOffset(offset:number,viewport:number,extent:number,forward:boolean,boundaries:readonly number[]):number{
 const max=Math.max(0,extent-viewport),clamp=(v:number)=>Math.max(0,Math.min(max,v));
 const step=Math.max(48,viewport-48),desired=clamp(offset+(forward?step:-step));
 // Align a group when it is near a page edge. A single oversized group
 // can still be traversed: never snap back to the same boundary.
 let result=desired,best=64;
 for(const raw of boundaries){
  const x=clamp(raw),delta=Math.abs(x-desired);
  if(delta<best&&(forward?x>offset+16:x<offset-16)){result=x;best=delta;}
 }
 return clamp(result);
}
export interface CommandSearchEntry{label:string;group:string;tab:string;id:string}
export function normalizeCommandText(text:string):string{return text.normalize('NFKC').toLowerCase().trim();}
export function rankCommand(entry:CommandSearchEntry,query:string,activeTab:string,recent:readonly string[]):number{
 const q=normalizeCommandText(query),terms=q.split(/\s+/).filter(Boolean);
 const label=normalizeCommandText(entry.label),group=normalizeCommandText(entry.group),id=normalizeCommandText(entry.id.replaceAll('-',' '));
 const haystack=label+' '+group+' '+id;
 if(!terms.every(term=>haystack.includes(term)))return -Infinity;
 let score=q?(label===q?1000:label.startsWith(q)?800:label.includes(q)?650:terms.every(x=>label.includes(x))?500:id.includes(q)?350:100):0;
 if(entry.tab===activeTab)score+=20;
 const index=recent.indexOf(entry.id);if(index>=0)score+=Math.max(1,15-index);
 return score;
}
