// SPDX-License-Identifier: MIT
import {assert} from '@office-ex/contracts';
import {previewModelPatch,resolveSlideConnector,patchCommand,type DocumentSnapshot,type DocumentCommand,type DeepReadonly,type Shape,type Geometry} from '@office-ex/core';

type Node=DeepReadonly<Shape>;
type Located={shape:Node;slideId:string;parents:readonly Node[];siblings:readonly Node[]};
function index(snapshot:DocumentSnapshot):Map<string,Located>{
 assert(snapshot.document.kind==='slides','invalid','Expected presentation');
 const out=new Map<string,Located>();
 function walk(shapes:readonly Node[],slideId:string,parents:readonly Node[]){
  for(const shape of shapes){out.set(shape.id,{shape,slideId,parents,siblings:shapes});if(shape.type==='group')walk(shape.children,slideId,[...parents,shape]);}
 }
 for(const slide of snapshot.document.slides)walk(slide.shapes,slide.id,[]);
 return out;
}
export function slideSelectionLocked(snapshot:DocumentSnapshot,ids:readonly string[],locks:ReadonlySet<string>):boolean{
 if(!ids.length||!locks.size)return false;
 const found=index(snapshot);
 return ids.some(id=>{
  const node=found.get(id);
  if(!node)return false;
  return locks.has(id)||node.parents.some(p=>locks.has(p.id))||[...locks].some(l=>found.get(l)?.parents.some(p=>p.id===id));
 });
}
/** A session lock is an editing guard, not native PPTX protection. Check
 * all model changes, including indirect group transforms and attached lines. */
export function assertSlideSessionLocks(snapshot:DocumentSnapshot,command:DocumentCommand,locks:ReadonlySet<string>):void{
 if(!locks.size)return;
 const before=index(snapshot),after=index(previewModelPatch(snapshot,command));
 const equal=(a:unknown,b:unknown)=>JSON.stringify(a)===JSON.stringify(b);
 for(const id of locks){
  const a=before.get(id);if(!a)continue;const b=after.get(id);
  assert(b&&a.slideId===b.slideId&&equal(a.shape,b.shape),'conflict','Unlock the selected object before editing');
  const ancestors=(n:Located)=>n.parents.map(p=>({id:p.id,geometry:p.geometry,flipH:p.flipH,flipV:p.flipV,hidden:p.hidden,space:p.type==='group'?p.childSpace:undefined}));
  assert(equal(ancestors(a),ancestors(b)),'conflict','Unlock the grouped object before transforming its parent');
  const oldIds=new Set(a.siblings.map(s=>s.id)),newIds=new Set(b.siblings.map(s=>s.id));
  const oldOrder=a.siblings.filter(s=>newIds.has(s.id)).map(s=>s.id),newOrder=b.siblings.filter(s=>oldIds.has(s.id)).map(s=>s.id);
  assert(oldOrder.indexOf(id)===newOrder.indexOf(id)&&equal(oldOrder.slice(0,oldOrder.indexOf(id)).slice().sort(),newOrder.slice(0,newOrder.indexOf(id)).slice().sort()),'conflict','Unlock the object before changing its layer');
  const resolve=(n:Located)=>resolveSlideConnector(n.shape,new Map(n.siblings.map(s=>[s.id,s])));
  assert(equal(resolve(a),resolve(b)),'conflict','Unlock the attached object before changing its connection');
 }
}
export function setSlideObjectHidden(snapshot:DocumentSnapshot,slideId:string,ids:readonly string[],hidden:boolean):DocumentCommand{
 assert(typeof hidden==='boolean'&&ids.length>0&&new Set(ids).size===ids.length,'invalid','Invalid object visibility selection');
 const doc=snapshot.document;assert(doc.kind==='slides','invalid','Expected presentation');
 const slideIndex=doc.slides.findIndex(s=>s.id===slideId);assert(slideIndex>=0,'invalid','Slide not found');
 const locations=new Map<string,readonly (string|number)[]>();
 function walk(shapes:readonly Node[],path:readonly (string|number)[]){for(const [i,s]of shapes.entries()){const at=[...path,i];locations.set(s.id,at);if(s.type==='group')walk(s.children,[...at,'children']);}}
 walk(doc.slides[slideIndex]!.shapes,['slides',slideIndex,'shapes']);
 const found=index(snapshot),operations:import('@office-ex/core').PatchOperation[]=[];
 for(const id of ids){const at=locations.get(id),item=found.get(id);assert(at&&item,'invalid','Object not found on this slide');if(!!item.shape.hidden===hidden)continue;operations.push(hidden?{op:'set',path:[...at,'hidden'],value:true}:{op:'delete',path:[...at,'hidden']});}
 return patchCommand(snapshot,'SLD-02',operations);
}
export interface MoveGuide {axis:'x'|'y';value:number}
export interface SnapMoveOptions {guides:boolean;grid:boolean;gridStep:number;tolerance:number;size:{width:number;height:number};others:readonly DeepReadonly<Geometry>[]}
/** Snap translation, never size. Axis-aligned selections only; nearest
 * guide wins over grid on each axis. All selected objects move together. */
export function snapSlideMove(geometries:Readonly<Record<string,DeepReadonly<Geometry>>>,delta:{x:number;y:number},options:SnapMoveOptions):{geometries:Record<string,Geometry>;guides:MoveGuide[]}{
 const entries=Object.entries(geometries);assert(entries.length>0,'invalid','Empty move');
 let dx=delta.x,dy=delta.y;const guides:MoveGuide[]=[];
 if(entries.every(([,g])=>g.rotation===0)&&(options.guides||options.grid)){
  const gs=entries.map(([,g])=>g),left=Math.min(...gs.map(g=>g.x)),right=Math.max(...gs.map(g=>g.x+g.width)),top=Math.min(...gs.map(g=>g.y)),bottom=Math.max(...gs.map(g=>g.y+g.height));
  for(const axis of ['x','y'] as const){
   const offset=axis==='x'?dx:dy,lo=axis==='x'?left:top,hi=axis==='x'?right:bottom,limit=axis==='x'?options.size.width:options.size.height;
   const anchors=[lo+offset,(lo+hi)/2+offset,hi+offset],targets=[0,limit/2,limit];
   for(const g of options.others)if(g.rotation===0){const a=axis==='x'?g.x:g.y,length=axis==='x'?g.width:g.height;targets.push(a,a+length/2,a+length);}
   let best:{shift:number;value:number}|undefined;
   if(options.guides)for(const value of targets)for(const anchor of anchors){const shift=value-anchor;if(Math.abs(shift)<=options.tolerance&&(!best||Math.abs(shift)<Math.abs(best.shift)))best={shift,value};}
   let next=offset;
   if(best){next+=best.shift;guides.push({axis,value:Math.round(best.value)});}
   else if(options.grid&&options.gridStep>0)next+=Math.round((lo+offset)/options.gridStep)*options.gridStep-(lo+offset);
   if(axis==='x')dx=next;else dy=next;
  }
 }
 return {geometries:Object.fromEntries(entries.map(([id,g])=>[id,{...g,x:Math.round(g.x+dx),y:Math.round(g.y+dy)}])),guides};
}
