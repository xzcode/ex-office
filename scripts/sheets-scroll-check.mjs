// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';

/** Verify fixed headers both before the asynchronous repaint and after it. */
export async function verifySheetsScrollHeaders(page){
 await page.waitForSelector('#sheets-scroll .sheets-corner');
 const evidence=await page.evaluate(async()=>{
  const grid=document.querySelector('#sheets-scroll'),corner=grid.querySelector('.sheets-corner');
  const raf=()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
  const initial={x:grid.scrollLeft,y:grid.scrollTop};
  function snapshot(){
   const box=grid.getBoundingClientRect(),c=corner.getBoundingClientRect(),cols=[...grid.querySelectorAll('.sheets-column-header')],rows=[...grid.querySelectorAll('.sheets-row-header')];
   const col=cols.find(el=>el.getBoundingClientRect().left>=box.left+grid.clientLeft+46&&el.getBoundingClientRect().right<=box.right);
   const row=rows.find(el=>el.getBoundingClientRect().top>=box.top+grid.clientTop+26&&el.getBoundingClientRect().bottom<=box.bottom);
   const cell=col&&row?grid.querySelector('[data-row="'+row.dataset.headerRow+'"][data-column="'+col.dataset.headerColumn+'"]'):null;
   const aligned=cell?{x:cell.getBoundingClientRect().left-col.getBoundingClientRect().left,y:cell.getBoundingClientRect().top-row.getBoundingClientRect().top}:null;
   return {x:grid.scrollLeft,y:grid.scrollTop,cornerX:c.left-box.left,cornerY:c.top-box.top,
    colY:cols.map(el=>el.getBoundingClientRect().top-box.top),rowX:rows.map(el=>el.getBoundingClientRect().left-box.left),
    firstCol:Math.min(...cols.map(el=>Number(el.dataset.headerColumn))),firstRow:Math.min(...rows.map(el=>Number(el.dataset.headerRow))),
    aligned,position:getComputedStyle(grid.querySelector('.sheets-cell-layer')).position};
  }
  try{
   grid.scrollTop=0;grid.scrollLeft=0;await raf();
   const baseline=snapshot(),steps=[];
   for(const [x,y] of [[0,317],[443,317],[443,10999],[1301,10999],[0,0]]){
    grid.scrollLeft=x;grid.scrollTop=y;
    // Force layout now, before the scheduled JS paint can be delivered.
    const before=snapshot();
    await raf();const after=snapshot();
    steps.push({x,y,before,after});
   }
   return {baseline,steps};
  }finally{grid.scrollLeft=initial.x;grid.scrollTop=initial.y;await raf();}
 });
 const near=(a,b,message)=>assert.ok(Number.isFinite(a)&&Math.abs(a-b)<=1.1,message+': '+a+' vs '+b);
 const base=evidence.baseline;
 assert.equal(base.position,'sticky');
 assert.ok(base.colY.length&&base.rowX.length,'Grid must have row and column headers');
 for(const step of evidence.steps){
  for(const state of [step.before,step.after]){
   near(state.x,step.x,'Horizontal scroll must occur');
   near(state.y,step.y,'Vertical scroll must occur');
   near(state.cornerX,base.cornerX,'Corner horizontal position');
   near(state.cornerY,base.cornerY,'Corner vertical position');
   assert.ok(state.colY.length&&state.rowX.length,'Headers must remain mounted');
   for(const y of state.colY)near(y,base.cornerY,'Column header must not move vertically');
   for(const x of state.rowX)near(x,base.cornerX,'Row header must not move horizontally');
  }
  assert.ok(step.after.aligned,'A visible data cell must align with its headers');
  near(step.after.aligned.x,0,'Column/data alignment');near(step.after.aligned.y,0,'Row/data alignment');
  if(step.x>0)assert.ok(step.after.firstCol>1,'Column virtualization must advance');
  if(step.y>0)assert.ok(step.after.firstRow>1,'Row virtualization must advance');
 }
}
