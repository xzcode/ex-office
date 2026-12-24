// SPDX-License-Identifier: MIT
import {assert,EMU_PER_CSS_PIXEL} from '@office-ex/contracts';
import type {Color,DeepReadonly,TextStyle} from '@office-ex/core';
import {assertPdfFontFamily,assertPdfTextCoverage,bundledFontFamily} from '@office-ex/pdf';
import {columnName,type SheetPrintPage} from '@office-ex/sheets';
const px=(n:number)=>n/EMU_PER_CSS_PIXEL+'px';
const cssColor=(v:DeepReadonly<Color>|undefined,fallback:string)=>v?.kind==='rgba'?'rgba('+[v.red,v.green,v.blue,v.alpha/255].join(',')+')':fallback;
function box(x:number,y:number,w:number,h:number):HTMLDivElement{
 const n=document.createElement('div');Object.assign(n.style,{position:'absolute',left:px(x),top:px(y),width:px(w),height:px(h),boxSizing:'border-box'});return n;
}
function textStyle(n:HTMLElement,style:DeepReadonly<TextStyle>,scale:number,printing:boolean){
 if(printing){for(const key of ['fontFamily','fontAscii','fontHighAnsi','fontEastAsia','fontComplex'] as const)assertPdfFontFamily(style[key]);assertPdfTextCoverage(n.textContent??'');}
 n.style.fontFamily=printing?bundledFontFamily(style.fontFamily):style.fontFamily??'sans-serif';
 n.style.fontSize=px((style.fontSize??139700)*scale);n.style.fontWeight=style.bold?'700':'400';n.style.fontStyle=style.italic?'italic':'normal';n.style.textDecoration=style.underline?'underline':'none';n.style.color=cssColor(style.color,'#20242c');
}
export function renderSheetPrintPage(target:HTMLElement,page:SheetPrintPage,base:DeepReadonly<TextStyle>,printing=false):void{
 target.style.position='relative';target.style.background='white';target.style.color='#20242c';target.style.width=px(page.width);target.style.height=px(page.height);target.dataset.sheetPrintPage=String(page.number);target.dataset.printSheet=page.sheetName;
 const font={fontFamily:'sans-serif',fontSize:127000,...base};
 for(const c of page.cells){
  const n=box(c.x,c.y,c.width,c.height),style={...base,...c.style};n.dataset.printCell=columnName(c.column)+c.row;
  Object.assign(n.style,{background:cssColor(c.style?.fill,'transparent'),display:'flex',flexDirection:'column',justifyContent:c.style?.verticalAlignment==='top'?'flex-start':c.style?.verticalAlignment==='bottom'?'flex-end':'center',padding:'0 '+px(18000*page.scale),overflow:'hidden'});
  if(page.gridLines)n.style.border='1px solid #cbd5e1';
  if(c.style?.border)n.style.border=px(c.style.border.width*page.scale)+' solid '+cssColor(c.style.border.color,'#20242c');
  for(const [side,b]of Object.entries(c.style?.borderEdges??{})){const line=b.line,thickness=line==='hair'?0.5:line==='medium'||line==='mediumDashed'?2:line==='thick'||line==='double'?3:1;const pattern=line==='double'?'double':line==='dotted'?'dotted':line.toLowerCase().includes('dash')?'dashed':'solid';n.style.setProperty('border-'+side,thickness*page.scale+'px '+pattern+' '+cssColor(b.color,'#20242c'));}
  if(c.style?.diagonalBorder){
   const d=c.style.diagonalBorder;assert(!printing,'unsupported','Diagonal border printing outside profile');
   n.style.backgroundImage=(d.up?'linear-gradient(to top right,transparent 49%, '+cssColor(d.color,'#20242c')+' 50%,transparent 51%)':'linear-gradient(to bottom right,transparent 49%, '+cssColor(d.color,'#20242c')+' 50%,transparent 51%)');
  }
  const t=document.createElement('span');t.className='sheet-print-text';t.textContent=c.text;t.dir='auto';
  Object.assign(t.style,{display:'block',flex:'none',textAlign:c.style?.alignment==='center'?'center':c.style?.alignment==='end'?'right':c.style?.alignment==='justify'?'justify':c.style?.alignment==='start'?'left':c.numeric?'right':'left',whiteSpace:c.style?.wrapText?'pre-wrap':'pre',overflowWrap:c.style?.wrapText?'anywhere':'normal',lineHeight:'1.14'});
  textStyle(t,style,page.scale,printing);n.append(t);target.append(n);
 }
 if(page.headings){
  const head=(text:string,x:number,y:number,w:number,h:number)=>{const n=box(x,y,w,h);n.textContent=text;Object.assign(n.style,{display:'flex',justifyContent:'center',alignItems:'center',border:'1px solid #cbd5e1',background:'#f3f4f6'});textStyle(n,{fontFamily:'sans-serif',fontSize:101600},page.scale,printing);target.append(n);};
  for(const c of page.columns)head(columnName(c.index),c.offset,page.body.y,c.size,20*9525*page.scale);
  for(const r of page.rows)head(String(r.index),page.body.x,r.offset,36*9525*page.scale,r.size);
 }
 const story=(text:string|undefined,y:number,kind:string)=>{if(!text)return;const n=box(page.body.x,y-120000,page.body.width,240000);n.dataset.printStory=kind;n.textContent=text;n.className='sheet-print-story';n.style.textAlign='center';n.style.whiteSpace='nowrap';n.style.lineHeight='1.12';n.style.display='flex';n.style.alignItems='center';n.style.justifyContent='center';textStyle(n,{...font,fontSize:127000},1,printing);target.append(n);};
 story(page.header,page.headerY,'header');story(page.footer,page.footerY,'footer');
}
/** Refuse clipped cell text on PDF output. Preview shows the same geometry. */
export function verifySheetPrintText(root:HTMLElement):void{
 for(const t of root.querySelectorAll<HTMLElement>('.sheet-print-text,.sheet-print-story')){
  const story=t.classList.contains('sheet-print-story'),parent=story?t:t.parentElement!;
  const a=t.getBoundingClientRect(),b=parent.getBoundingClientRect();
  // Font ink may extend outside the CSS line box without being clipped:
  // check the owning cell's actual content clip, not the span's line box.
  const range=document.createRange();range.selectNodeContents(t);
  const ink=Array.from(range.getClientRects());
  const tolerance=1.25;
  const inside=(r:DOMRect)=>r.left>=b.left-tolerance&&r.right<=b.right+tolerance&&r.top>=b.top-tolerance&&r.bottom<=b.bottom+tolerance;
  assert(t.scrollWidth<=t.clientWidth+1&&inside(a)&&ink.every(inside),'unsupported','Sheet print text does not fit its cell or header/footer');
 }
}
