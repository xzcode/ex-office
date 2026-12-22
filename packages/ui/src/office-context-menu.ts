// SPDX-License-Identifier: MIT
/** Shared contextual commands reuse the real mounted editor controls. */
export interface ContextCommand {id:string;label?:string;disabled?:boolean;action?:()=>void;separator?:boolean}
let dismissCurrent:(()=>void)|undefined;
export function openOfficeContextMenu(root:HTMLElement,anchor:HTMLElement,position:{x:number;y:number},commands:readonly ContextCommand[],label:string):void{
 dismissCurrent?.();
 if(!root.isConnected||root.querySelector('dialog[open]'))return;
 const menu=document.createElement('div');menu.className='office-context-menu';menu.setAttribute('role','menu');menu.setAttribute('aria-label',label);
 const controller=new AbortController(),signal=controller.signal;
 let observer:MutationObserver;
 const close=(restore=false)=>{controller.abort();observer.disconnect();menu.remove();if(dismissCurrent===dismiss)dismissCurrent=undefined;if(restore&&anchor.isConnected)anchor.focus({preventScroll:true});};
 const dismiss=()=>close();
 dismissCurrent=dismiss;
 observer=new MutationObserver(()=>{if(!menu.isConnected)close();});
 for(const item of commands){
  if(item.separator&&menu.childElementCount){const separator=document.createElement('div');separator.className='office-context-separator';separator.setAttribute('role','separator');menu.append(separator);}
  const target=item.action?undefined:root.querySelector<HTMLButtonElement>('#'+item.id);
  if(!target&&!item.action)continue;
  const caption=item.label??target?.getAttribute('aria-label')??target?.title??target?.textContent?.trim();
  if(!caption)continue;
  const b=document.createElement('button');b.type='button';b.className='office-context-command';b.dataset.command=item.id;b.textContent=caption;b.setAttribute('role','menuitem');b.tabIndex=-1;
  b.disabled=!!item.disabled||!!target?.disabled;
  b.onclick=()=>{if(b.disabled)return;close(true);if(item.action)item.action();else if(target?.isConnected&&!target.disabled)target.click();};
  menu.append(b);
 }
 const buttons=()=>Array.from(menu.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'));
 if(!buttons().length){close();return;}
 root.append(menu);observer.observe(document.body,{childList:true,subtree:true});
 const bounds=menu.getBoundingClientRect();
 menu.style.left=Math.max(6,Math.min(position.x,window.innerWidth-bounds.width-6))+'px';menu.style.top=Math.max(6,Math.min(position.y,window.innerHeight-bounds.height-6))+'px';
 document.addEventListener('pointerdown',event=>{if(event.target instanceof Node&&!menu.contains(event.target))close();},{capture:true,signal});
 window.addEventListener('resize',dismiss,{signal});
 menu.addEventListener('contextmenu',event=>event.preventDefault(),{signal});
 menu.addEventListener('keydown',event=>{
  event.stopPropagation();const items=buttons(),at=items.indexOf(document.activeElement as HTMLButtonElement);
  if(event.key==='Escape'||event.key==='Tab'){event.preventDefault();close(true);return;}
  if(['ArrowDown','ArrowUp','Home','End'].includes(event.key)){
   event.preventDefault();const next=event.key==='Home'?0:event.key==='End'?items.length-1:(at+(event.key==='ArrowDown'?1:-1)+items.length)%items.length;items[next]?.focus();return;
  }
 },{signal});
 buttons()[0]!.focus({preventScroll:true});
}
export function contextMenuShortcut(event:KeyboardEvent):boolean{return event.key==='ContextMenu'||event.shiftKey&&event.key==='F10';}
export function contextAnchor(anchor:HTMLElement):{x:number;y:number}{const r=anchor.getBoundingClientRect();return {x:r.left+Math.min(20,r.width),y:r.top+Math.min(24,r.height)};}
