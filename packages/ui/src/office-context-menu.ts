// SPDX-License-Identifier: MIT
/** Shared contextual commands reuse the real mounted editor controls. */
import {officeIcon} from './office-ribbon.js';
export interface ContextCommand {id:string;label?:string;disabled?:boolean;action?:()=>void;separator?:boolean;quick?:boolean}
let dismissCurrent:(()=>void)|undefined;
export function openOfficeContextMenu(root:HTMLElement,anchor:HTMLElement,position:{x:number;y:number},commands:readonly ContextCommand[],label:string):void{
 dismissCurrent?.();
 if(!root.isConnected||root.querySelector('dialog[open]'))return;
 const menu=document.createElement('div');menu.className='office-context-menu';menu.setAttribute('role','menu');menu.setAttribute('aria-label',label);
 const controller=new AbortController(),signal=controller.signal;
 const quick=document.createElement('div');quick.className='office-context-quick';quick.setAttribute('role','group');
 let observer:MutationObserver;
 const close=(restore=false)=>{controller.abort();observer.disconnect();menu.remove();if(dismissCurrent===dismiss)dismissCurrent=undefined;if(restore&&anchor.isConnected)anchor.focus({preventScroll:true});};
 const dismiss=()=>close();
 dismissCurrent=dismiss;
 observer=new MutationObserver(()=>{if(!menu.isConnected)close();});
 for(const item of commands){
  if(!item.quick&&item.separator&&menu.childElementCount){const separator=document.createElement('div');separator.className='office-context-separator';separator.setAttribute('role','separator');menu.append(separator);}
  const target=item.action?undefined:root.querySelector<HTMLButtonElement>('#'+item.id);
  if(!target&&!item.action)continue;
  const caption=item.label??target?.getAttribute('aria-label')??target?.title??target?.textContent?.trim();
  if(!caption)continue;
  const b=document.createElement('button');b.type='button';b.className='office-context-command';b.dataset.command=item.id;b.setAttribute('aria-label',caption);b.tabIndex=-1;
  const icon=document.createElement('span');icon.className='office-context-icon';icon.setAttribute('aria-hidden','true');if(target?.dataset.officeIcon)icon.append(officeIcon(target.dataset.officeIcon));
  const text=document.createElement('span');text.className='office-context-label';text.textContent=caption;
  const meta=document.createElement('span');meta.className='office-context-meta';meta.setAttribute('aria-hidden','true');const pressed=target?.getAttribute('aria-pressed');
  if(pressed!==null&&pressed!==undefined){b.setAttribute('role','menuitemcheckbox');b.setAttribute('aria-checked',pressed);meta.textContent=pressed==='true'?'✓':'';}
  else{b.setAttribute('role','menuitem');meta.textContent=target?.getAttribute('aria-keyshortcuts')?.replace('Control','Ctrl')??'';}
  b.append(icon,text,meta);
  b.disabled=!!item.disabled||!!target?.disabled;
  b.onclick=()=>{if(b.disabled)return;close(true);if(item.action)item.action();else if(target?.isConnected&&!target.disabled)target.click();};
  if(item.quick&&target?.dataset.officeIcon){b.classList.add('office-context-quick-command');b.title=caption;quick.append(b);}else menu.append(b);
 }
 if(quick.childElementCount)menu.prepend(quick);
 const buttons=()=>Array.from(menu.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'));
 if(!buttons().length){close();return;}
 root.append(menu);observer.observe(document.body,{childList:true,subtree:true});
 const bounds=menu.getBoundingClientRect();
 menu.style.left=Math.max(6,Math.min(position.x,window.innerWidth-bounds.width-6))+'px';menu.style.top=Math.max(6,Math.min(position.y,window.innerHeight-bounds.height-6))+'px';
 // A navigation scroll changes its offsets immediately, but its event may
 // arrive after this menu opens. Compare with the opening position so that
 // a queued old event cannot dismiss a newly invoked keyboard menu.
 const scrollPosition=(node:Node):readonly [number,number]|undefined=>node===document?[window.scrollX,window.scrollY]:node instanceof Element?[node.scrollLeft,node.scrollTop]:undefined;
 const openingScroll=new Map<Node,readonly [number,number]>();
 for(let node:HTMLElement|null=anchor;node;node=node.parentElement)openingScroll.set(node,[node.scrollLeft,node.scrollTop]);
 openingScroll.set(document,[window.scrollX,window.scrollY]);
 document.addEventListener('pointerdown',event=>{if(event.target instanceof Node&&!menu.contains(event.target))close();},{capture:true,signal});
 window.addEventListener('resize',dismiss,{signal});
 document.addEventListener('scroll',event=>{
  if(!(event.target instanceof Node)||menu.contains(event.target))return;
  const before=openingScroll.get(event.target),now=scrollPosition(event.target);
  if(before&&now&&before[0]===now[0]&&before[1]===now[1])return;
  close();
 },{capture:true,signal});
 menu.addEventListener('contextmenu',event=>event.preventDefault(),{signal});
 menu.addEventListener('keydown',event=>{
  event.stopPropagation();const items=buttons(),at=items.indexOf(document.activeElement as HTMLButtonElement);
  if(event.key==='Escape'||event.key==='Tab'){event.preventDefault();close(true);return;}
  if(['ArrowDown','ArrowUp','Home','End'].includes(event.key)){
   event.preventDefault();const next=event.key==='Home'?0:event.key==='End'?items.length-1:(at+(event.key==='ArrowDown'?1:-1)+items.length)%items.length;items[next]?.focus({preventScroll:true});items[next]?.scrollIntoView({block:'nearest'});return;
  }
 },{signal});
 buttons()[0]!.focus({preventScroll:true});
}
export function contextMenuShortcut(event:KeyboardEvent):boolean{return event.key==='ContextMenu'||event.shiftKey&&event.key==='F10';}
export function contextAnchor(anchor:HTMLElement):{x:number;y:number}{const r=anchor.getBoundingClientRect();return {x:r.left+Math.min(20,r.width),y:r.top+Math.min(24,r.height)};}
