// SPDX-License-Identifier: MIT
/** Release view-owned observers and scheduled work before replacing editor DOM.
 * Weak ownership avoids keeping detached documents alive. Model state remains
 * owned by the document tab; cleanup must never commit or discard an edit. */
const resources=new WeakMap<HTMLElement,Set<()=>void>>();
const marker='data-workspace-resources';
export function registerWorkspaceCleanup(root:HTMLElement,cleanup:()=>void):()=>void{
 let entries=resources.get(root);
 if(!entries){entries=new Set();resources.set(root,entries);root.setAttribute(marker,'');}
 const owned=entries;let disposed=false;
 const dispose=()=>{
  if(disposed)return;disposed=true;owned.delete(dispose);
  if(!owned.size){resources.delete(root);root.removeAttribute(marker);}
  cleanup();
 };
 owned.add(dispose);return dispose;
}
export function disposeWorkspaceResources(container:ParentNode):void{
 const roots=[...(container instanceof HTMLElement&&container.hasAttribute(marker)?[container]:[]),...container.querySelectorAll<HTMLElement>('['+marker+']')];
 for(const root of roots)for(const dispose of [...resources.get(root)??[]])dispose();
}
