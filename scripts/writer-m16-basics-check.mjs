// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
/** Exercise a fresh editable DOCX before the earlier Writer workflows.
 * Undo every inserted run to restore the pristine test document. */
export async function verifyWriterM16Basics(page){
 const input=page.locator('#writer-page-input'),paper=page.locator('#writer-native-page');
 await input.waitFor({state:'visible'});await input.focus();
 const before=await page.locator('#document-status').textContent();
 const bold=await revealControl(page,'#writer-bold');
 assert.ok(await bold.isEnabled(),'Bold must be available at a collapsed caret');
 await bold.click();assert.equal(await bold.getAttribute('aria-pressed'),'true');
 const size=await revealControl(page,'#writer-font-size');
 await size.fill('18');await size.press('Tab');
 assert.equal(await page.locator('#document-status').textContent(),before,'Staging formatting must not mutate the document');
 await input.focus();await page.keyboard.insertText('M16');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='M16'&&e.style.fontWeight==='700'&&parseFloat(e.style.fontSize)===24));
 await bold.click();assert.equal(await bold.getAttribute('aria-pressed'),'false');
 const superButton=await revealControl(page,'#writer-superscript');await superButton.click();
 assert.equal(await superButton.getAttribute('aria-pressed'),'true');
 await page.keyboard.insertText('2');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='2'&&parseFloat(e.style.top)<0&&parseFloat(e.style.fontSize)<24));
 const subButton=await revealControl(page,'#writer-subscript');await subButton.click();
 assert.equal(await superButton.getAttribute('aria-pressed'),'false');assert.equal(await subButton.getAttribute('aria-pressed'),'true');
 await page.keyboard.insertText('3');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='3'&&parseFloat(e.style.top)>0));
 await subButton.click();await page.keyboard.insertText('normal');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='normal'&&!e.style.top&&parseFloat(e.style.fontSize)===24));
 // Four actual insertions, no history entries for toolbar choices.
 for(let i=0;i<4;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')].every(e=>!e.textContent.replace(/\u200b/g,'').trim()));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 // M16.2: choosing an underline variant stages only the next input.
 const underline=await revealControl(page,'#writer-underline-style');
 const status=await page.locator('#document-status').textContent();
 await underline.selectOption('double');
 assert.equal(await page.locator('#document-status').textContent(),status);
 await input.focus();await page.keyboard.insertText('Double');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Double'&&e.style.textDecorationLine==='underline'&&e.style.textDecorationStyle==='double'));
 await underline.selectOption('wave');const strike=await revealControl(page,'#writer-strike');await strike.click();await input.focus();await page.keyboard.insertText('Wave');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Wave'&&getComputedStyle(e).textDecorationLine==='underline'&&getComputedStyle(e).textDecorationStyle==='wavy'&&[...e.querySelectorAll('span')].some(child=>getComputedStyle(child).textDecorationLine.includes('line-through'))));
 await strike.click();await underline.selectOption('none');await input.focus();await page.keyboard.insertText('Plain');
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Plain'&&e.style.textDecorationLine==='none'));
 for(let i=0;i<3;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')].every(e=>!e.textContent.replace(/\u200b/g,'').trim()));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 // M16.3 page break must split at the caret, not move the entire paragraph.
 await input.focus();await page.keyboard.insertText('LeftRight');
 await input.press('Home');for(let i=0;i<4;i++)await input.press('ArrowRight');
 await input.press('Control+Enter');
 await page.waitForFunction(()=>document.querySelector('.writer-native-workspace')?.dataset.pages==='2'&&document.querySelector('#writer-native-page')?.textContent==='Right');
 assert.equal(await page.locator('#writer-go-page').inputValue(),'2');
 await page.locator('#writer-native-previous').click();
 await page.waitForFunction(()=>document.querySelector('#writer-native-page')?.textContent==='Left');
 await page.locator('#undo').click();await page.locator('#undo').click();
 await page.waitForFunction(()=>document.querySelector('.writer-native-workspace')?.dataset.pages==='1'&&[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')].every(e=>!e.textContent.replace(/\u200b/g,'').trim()));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 // Move an actual inline PNG into its own centered paragraph via the ribbon.
 await input.focus();await page.keyboard.insertText('BeforeAfter');
 await input.press('Home');for(let i=0;i<6;i++)await input.press('ArrowRight');
 const insertImage=await revealControl(page,'#writer-insert-inline-image');
 const choosing=page.waitForEvent('filechooser');await insertImage.click();
 await (await choosing).setFiles({name:'writer-layout.png',mimeType:'image/png',buffer:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAGCAIAAABxZ0isAAAAHklEQVR4nGP8z8Cgl7mKAQMw6mITZWBgYMIqSl0JAOavA4uzO/5KAAAAAElFTkSuQmCC','base64')});
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')].some(e=>e.textContent==='BeforeAfter'&&e.querySelector('img')));
 const move=await revealControl(page,'#writer-image-own-paragraph');assert.ok(await move.isEnabled());await move.click();
 await page.waitForFunction(()=>{const p=[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')];return p.length===3&&p[0].textContent==='Before'&&p[1].querySelector('img')&&p[1].textContent===''&&getComputedStyle(p[1]).textAlign==='center'&&p[2].textContent==='After';});
 for(let i=0;i<3;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>!document.querySelector('#writer-native-page img')&&[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')].every(e=>!e.textContent.replace(/\u200b/g,'').trim()));
 assert.equal(await page.locator('#undo').isEnabled(),false);
 // Native floating anchor: actual text flow and editable x/y offsets.
 await input.focus();await page.keyboard.insertText('Words flow beside the picture. '.repeat(48));
 const floatInsert=await revealControl(page,'#writer-insert-inline-image');
 const floatChoosing=page.waitForEvent('filechooser');await floatInsert.click();
 await (await floatChoosing).setFiles({name:'writer-float.png',mimeType:'image/png',buffer:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAGCAIAAABxZ0isAAAAHklEQVR4nGP8z8Cgl7mKAQMw6mITZWBgYMIqSl0JAOavA4uzO/5KAAAAAElFTkSuQmCC','base64')});
 await page.waitForFunction(()=>!!document.querySelector('#writer-native-page img'));
 async function wrap(mode,x,y){
  await (await revealControl(page,'#writer-picture-wrap')).click();
  await page.locator('#writer-picture-wrap-dialog').waitFor({state:'visible'});
  await page.locator('#writer-picture-wrap-mode').selectOption(mode);
  if(mode!=='inline'){await page.locator('#writer-picture-offset-x').fill(String(x));await page.locator('#writer-picture-offset-y').fill(String(y));}
  await page.locator('#writer-picture-wrap-apply').click();
  await page.locator('#writer-picture-wrap-dialog').waitFor({state:'hidden'});
 }
 await wrap('left',12,0);
 await page.waitForFunction(()=>document.querySelector('#writer-native-page .writer-floating-picture')?.getAttribute('data-wrap-side')==='left');
 const floatWidth=await revealControl(page,'#writer-native-image-width');await floatWidth.fill('80');await floatWidth.press('Tab');
 await page.waitForFunction(()=>{const f=document.querySelector('#writer-native-page .writer-floating-picture img');return f&&Math.abs(parseFloat(f.style.width)-80*4/3)<.01;});
 // Verify actual browser text-range positions, not only a CSS class.
 await page.waitForFunction(()=>{
  const p=document.querySelector('#writer-native-page .writer-native-paragraph:has(.writer-floating-picture)'),img=p?.querySelector('img');if(!p||!img)return false;
  const pic=img.getBoundingClientRect(),text=[...p.querySelectorAll('span')].find(e=>e.firstChild?.nodeType===Node.TEXT_NODE&&e.textContent.includes('Words flow'));
  if(!text)return false;
  const scale=pic.width/parseFloat(img.style.width),origin=p.getBoundingClientRect().left;
  if(Math.abs(pic.left-origin-16*scale)>2)return false;
  const r=document.createRange(),n=text.firstChild;r.setStart(n,0);r.setEnd(n,1);
  if(r.getBoundingClientRect().left<pic.right+6*4/3*scale-2)return false;
  for(let i=1;i<n.length;i++){r.setStart(n,i);r.setEnd(n,i+1);const b=r.getBoundingClientRect();if(b.top>=pic.bottom-1&&b.left<pic.right-2)return true;}
  return false;
 });
 await wrap('right',250,18);
 await page.waitForFunction(()=>{
  const p=document.querySelector('#writer-native-page .writer-native-paragraph:has(.writer-floating-picture)'),f=p?.querySelector('.writer-floating-picture'),img=f?.querySelector('img');if(!p||!img||f.dataset.wrapSide!=='right')return false;
  const b=img.getBoundingClientRect(),origin=p.getBoundingClientRect(),scale=b.width/parseFloat(img.style.width);
  return Math.abs(b.left-origin.left-250*4/3*scale)<2&&Math.abs(b.top-origin.top-18*4/3*scale)<2;
 });
 await wrap('inline',0,0);
 await page.waitForFunction(()=>!!document.querySelector('#writer-native-page img')&&!document.querySelector('#writer-native-page .writer-floating-picture'));
 for(let i=0;i<6;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>{const p=[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')];return p.length>0&&!document.querySelector('#writer-native-page img')&&p.every(e=>!e.textContent.replace(/\u200b/g,'').trim());});
 assert.equal(await page.locator('#undo').isEnabled(),false);
 await input.focus();
 // Author a real custom paragraph style and apply it after clearing direct run formatting.
 await input.focus();await page.keyboard.insertText('Custom style sample');await input.press('Control+a');
 await (await revealControl(page,'#writer-bold')).click();
 const styleSize=await revealControl(page,'#writer-font-size');await styleSize.fill('18');await styleSize.press('Tab');
 await (await revealControl(page,'#writer-create-style')).click();
 await page.locator('#writer-create-style-dialog').waitFor({state:'visible'});
 await page.locator('#writer-new-style-name').fill('M16 Custom Heading');
 await page.locator('#writer-new-style-kind').selectOption('paragraph');
 await page.locator('#writer-create-style-apply').click();
 await page.locator('#writer-create-style-dialog').waitFor({state:'hidden'});
 const styles=await revealControl(page,'#writer-paragraph-style');
 const option=styles.locator('option').filter({hasText:'M16 Custom Heading'});await option.waitFor({state:'attached'});
 const styleId=await option.getAttribute('value');assert.match(styleId,/^OexStyle-/);
 await (await revealControl(page,'#writer-manage-styles')).click();
 await page.locator('#writer-manage-styles-dialog').waitFor({state:'visible'});
 await page.locator('#writer-manage-style-choice').selectOption(styleId);
 await page.locator('#writer-manage-style-name').fill('M16 Renamed Heading');
 await page.locator('#writer-rename-style').click();
 await page.locator('#writer-manage-styles-dialog').waitFor({state:'hidden'});
 await page.locator('#writer-paragraph-style option').filter({hasText:'M16 Renamed Heading'}).waitFor({state:'attached'});
 await input.focus();await input.press('Control+a');
 await (await revealControl(page,'#writer-clear-character')).click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Custom style sample'&&e.style.fontWeight==='400'));
 await (await revealControl(page,'#writer-paragraph-style')).selectOption(styleId);
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Custom style sample'&&e.style.fontWeight==='700'&&parseFloat(e.style.fontSize)===24));
 await input.focus();await input.press('Control+a');
 const updatedSize=await revealControl(page,'#writer-font-size');await updatedSize.fill('22');await updatedSize.press('Tab');
 await (await revealControl(page,'#writer-manage-styles')).click();
 await page.locator('#writer-manage-styles-dialog').waitFor({state:'visible'});
 assert.equal(await page.locator('#writer-delete-style').isDisabled(),true);
 await page.locator('#writer-update-style').click();
 await page.locator('#writer-manage-styles-dialog').waitFor({state:'hidden'});
 await input.focus();await input.press('Control+a');
 await (await revealControl(page,'#writer-clear-character')).click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#writer-native-page .writer-native-paragraph span')].some(e=>e.textContent==='Custom style sample'&&e.style.fontWeight==='700'&&Math.abs(parseFloat(e.style.fontSize)-22*4/3)<.01));
 // Create and delete a separate unused definition; never remove an applied one.
 await (await revealControl(page,'#writer-create-style')).click();
 await page.locator('#writer-create-style-dialog').waitFor({state:'visible'});
 await page.locator('#writer-new-style-name').fill('M16 Unused');
 await page.locator('#writer-new-style-kind').selectOption('character');
 await page.locator('#writer-create-style-apply').click();
 await page.locator('#writer-create-style-dialog').waitFor({state:'hidden'});
 const unused=await page.locator('#writer-character-style option').filter({hasText:'M16 Unused'}).getAttribute('value');
 await (await revealControl(page,'#writer-manage-styles')).click();
 await page.locator('#writer-manage-style-choice').selectOption(unused);
 assert.equal(await page.locator('#writer-delete-style').isEnabled(),true);
 await page.locator('#writer-delete-style').click();
 await page.locator('#writer-manage-styles-dialog').waitFor({state:'hidden'});
 assert.equal(await page.locator('#writer-character-style option').filter({hasText:'M16 Unused'}).count(),0);
 for(let i=0;i<12;i++)await page.locator('#undo').click();
 await page.waitForFunction(()=>{const p=[...document.querySelectorAll('#writer-native-page .writer-native-paragraph')];return p.length>0&&p.every(e=>!e.textContent.replace(/\u200b/g,'').trim());});
 assert.equal(await page.locator('#undo').isEnabled(),false);
 assert.equal(await page.locator('#writer-paragraph-style option').filter({hasText:'M16 Custom Heading'}).count(),0);
 await input.focus();
}
