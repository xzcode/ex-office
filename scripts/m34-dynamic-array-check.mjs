// SPDX-License-Identifier: MIT
import assert from 'node:assert/strict';
import {revealControl} from './ribbon-test-controls.mjs';
import {verifyM48Functions,verifySavedM48Functions} from './m48-functions-check.mjs';
import {verifyM49Volatile,verifySavedM49Volatile} from './m49-volatile-check.mjs';
import {verifyM50StatFin,verifySavedM50StatFin} from './m50-stat-fin-check.mjs';
import {verifyM52Statistics,verifySavedM52Statistics} from './m52-statistics-check.mjs';
import {verifyM52Matrix,verifySavedM52Matrix} from './m52-matrix-check.mjs';
import {verifyM52Finance,verifySavedM52Finance} from './m52-finance-check.mjs';
import {verifyM52Utility,verifySavedM52Utility} from './m52-utility-check.mjs';
import {verifyM52Engineering,verifySavedM52Engineering} from './m52-engineering-check.mjs';
import {verifyM52TextPivot,verifySavedM52TextPivot} from './m52-text-pivot-check.mjs';
import {verifyM52OddCoupon,verifySavedM52OddCoupon} from './m52-odd-coupon-check.mjs';
import {verifyM52LinksXml,verifySavedM52LinksXml} from './m52-links-xml-check.mjs';

/** Native worker/grid coverage; derived values must never become source cells. */
export async function verifyM34DynamicArrays(page){
 const address=page.locator('#sheets-address'),formula=page.locator('#sheets-formula'),scroll=page.locator('#sheets-scroll');
 const go=async at=>{await address.fill(at);await address.press('Enter');};
 const type=async(at,source)=>{await go(at);await formula.fill(source);await formula.press('Enter');};
 const values=async expected=>page.waitForFunction(expected=>Object.entries(expected).every(([at,value])=>document.querySelector('[data-address="'+at+'"]')?.textContent===value),expected);

 await type('AA1','=SEQUENCE(2,2)');await go('AB2');await values({AA1:'1',AB1:'2',AA2:'3',AB2:'4'});
 assert.equal(await formula.inputValue(),'=SEQUENCE(2,2)','A derived cell shows its anchor formula');
 assert.equal(await formula.evaluate(input=>input.readOnly),true);
 assert.equal(await page.locator('[data-address="AB2"]').getAttribute('aria-readonly'),'true');
 assert.equal(await page.locator('[data-address="AB2"]').getAttribute('data-spill-anchor'),'AA1');
 assert.equal(await page.locator('#sheets-insert-function').isDisabled(),true);
 await formula.focus();await page.keyboard.insertText('99');assert.equal(await formula.inputValue(),'=SEQUENCE(2,2)','Typing cannot replace a derived formula');

 await go('AA1:AB2');await (await revealControl(page,'#sheet-statistics-open')).click();
 const stats=page.locator('#sheet-statistics-dialog');await stats.waitFor({state:'visible'});
 assert.equal(await stats.locator('[data-statistic="numericCount"]').textContent(),'4');
 assert.equal(await stats.locator('[data-statistic="sum"]').textContent(),'10');
 await page.locator('#sheet-statistics-close').click();await stats.waitFor({state:'detached'});
 await type('AC1','=SUM(AA1#)');await values({AC1:'10'});

 // Changing the anchor invalidates both the old derived cells and dependants.
 await type('AA1','=SEQUENCE(1,1,9)');await values({AA1:'9',AB1:'',AA2:'',AB2:'',AC1:'9'});
 assert.equal(await page.locator('[data-address="AB2"]').getAttribute('data-spill-anchor'),null);
 await page.locator('#undo').click();await values({AA1:'1',AB1:'2',AA2:'3',AB2:'4',AC1:'10'});
 await page.locator('#redo').click();await values({AA1:'9',AB1:'',AA2:'',AB2:'',AC1:'9'});
 await page.locator('#undo').click();await values({AA1:'1',AB1:'2',AA2:'3',AB2:'4',AC1:'10'});

 await type('AB5','99');await type('AA4','=SEQUENCE(2,2,10)');
 await values({AA4:'#SPILL!',AB4:'',AA5:'',AB5:'99'});
 await go('AB5');assert.equal(await formula.evaluate(input=>input.readOnly),false,'A real obstruction remains editable');
 await scroll.focus();await scroll.press('Delete');await values({AA4:'10',AB4:'11',AA5:'12',AB5:'13'});

 await type('AC3','=LET(total,SUM(AA1#),total*2)');await values({AC3:'20'});
 await type('AC4','=LAMBDA(amount,amount+1)(5)');await values({AC4:'6'});
 await type('AC5','=XLOOKUP(3,AA1:AA2,AB1:AB2,"",0,2)');await values({AC5:'4'});
 // M35/M36 use the same real worksheet, worker and function wizard.
 await go('AA7');await page.locator('#sheets-insert-function').click();
 const dialog=page.locator('#sheets-function-dialog');await dialog.waitFor({state:'visible'});
 await page.locator('#sheets-function-search').fill('TAKE');
 await page.locator('#sheets-function-list').selectOption('TAKE');
 await page.locator('#sheets-function-insert').click();
 await page.locator('#sheets-function-arg-0').fill('SEQUENCE(3,2)');
 await page.locator('#sheets-function-arg-1').fill('-2');
 const apply=page.locator('#sheets-function-arguments-apply');
 await page.waitForFunction(()=>document.getElementById('sheets-function-result')?.dataset.state==='valid');
 await apply.click();await dialog.waitFor({state:'hidden'});
 await go('AB8');await values({AA7:'3',AB7:'4',AA8:'5',AB8:'6'});
 await type('AC7','=MAP(AA7#,LAMBDA(x,x*2))');await go('AD8');await values({AC7:'6',AD7:'8',AC8:'10',AD8:'12'});
 await type('AE7','=REDUCE(0,AC7#,LAMBDA(acc,item,acc+item))');await values({AE7:'36'});
 await type('AA10','=MAKEARRAY(2,2,LAMBDA(rr,cc,rr*cc))');await go('AB11');await values({AA10:'1',AB10:'2',AA11:'2',AB11:'4'});
 await type('AA13','=SCAN(0,AA10#,LAMBDA(acc,item,acc+item))');await go('AB14');await values({AA13:'1',AB13:'3',AA14:'5',AB14:'9'});
 await type('AC13','=BYROW(AA13#,LAMBDA(items,SUM(items)))');await go('AC14');await values({AC13:'4',AC14:'14'});
 // M37: category discovery, financial arguments and worker/native scalar calculation.
 await go('AA16');await page.locator('#sheets-insert-function').click();await dialog.waitFor({state:'visible'});
 await page.locator('#sheets-function-category').selectOption('financial');
 await page.locator('#sheets-function-search').fill('PMT');
 await page.locator('#sheets-function-list').selectOption('PMT');
 await page.locator('#sheets-function-insert').click();
 await page.locator('#sheets-function-arg-0').fill('0');
 await page.locator('#sheets-function-arg-1').fill('4');
 await page.locator('#sheets-function-arg-2').fill('100');
 await page.waitForFunction(()=>document.getElementById('sheets-function-result')?.dataset.state==='valid'&&document.getElementById('sheets-function-result')?.textContent==='-25');
 await apply.click();await dialog.waitFor({state:'hidden'});await values({AA16:'-25'});
 await type('AB16','=DEC2BIN(10,5)');await values({AB16:'01010'});
 await type('AC16','=PERCENTILE.INC(AA1#,0.5)');await values({AC16:'2.5'});
 await type('AD16','=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,7))');await values({AD16:'5'});
 await type('AE16','=BITOR(6,1)');await values({AE16:'7'});
 await type('AA17','=IRR({-100;110})');await values({AA17:'0.1'});
 await type('AB17','=GCD(24,36)');await values({AB17:'12'});
 // M47: rectangular database criteria and new category, argument wizard,
 // native calculation and recalculation after editing a precedent.
 const pasteM47=async(at,txt)=>{await go(at);await scroll.evaluate((node,text)=>{const data=new DataTransfer();data.setData('text/plain',text);node.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));},txt);};
 await pasteM47('AH1','Region\tProduct\tAmount\nEast\tA\t10\nWest\tA\t20\nEast\tB\t30');
 await pasteM47('AL1','Region\tAmount\nEast\t>=20');
 await go('AC17');await page.locator('#sheets-insert-function').click();await dialog.waitFor({state:'visible'});
 await page.locator('#sheets-function-category').selectOption('database');await page.locator('#sheets-function-search').fill('DSUM');
 await page.locator('#sheets-function-list').selectOption('DSUM');await page.locator('#sheets-function-insert').click();
 await page.locator('#sheets-function-arg-0').fill('AH1:AJ4');await page.locator('#sheets-function-arg-1').fill('"Amount"');await page.locator('#sheets-function-arg-2').fill('AL1:AM2');
 await page.waitForFunction(()=>document.getElementById('sheets-function-result')?.dataset.state==='valid'&&document.getElementById('sheets-function-result')?.textContent==='30');
 await apply.click();await dialog.waitFor({state:'hidden'});await values({AC17:'30'});
 await type('AJ4','50');await go('AC17');await values({AC17:'50'});
 await type('AD17','=NORM.S.DIST(0,TRUE)');await values({AD17:'0.5'});
 await type('AE17','=TEXTJOIN("-",TRUE,{"A";"B";"C"})');await values({AE17:'A-B-C'});

 await verifyM48Functions(page);
 await verifyM49Volatile(page);
 await verifyM50StatFin(page);
 await verifyM52Statistics(page);
 await verifyM52Matrix(page);
 await verifyM52Finance(page);
 await verifyM52Utility(page);
 await verifyM52Engineering(page);
 await verifyM52TextPivot(page);
 await verifyM52OddCoupon(page);
 await verifyM52LinksXml(page);
 // M38: create an absolute named range, call and rename a workbook LAMBDA.
 const names=page.locator('#sheet-name-manager-dialog');
 const openNames=async()=>{await (await revealControl(page,'#sheet-name-manager')).click();await names.waitFor({state:'visible'});};
 const saveName=async()=>{await page.locator('#sheet-defined-name-apply').click();await names.waitFor({state:'detached'});};
 await go('AA1:AA2');await openNames();
 await page.locator('#sheet-defined-name').fill('M38Numbers');
 assert.match(await page.locator('#sheet-defined-name-source').inputValue(),/!\$AA\$1:\$AA\$2$/);
 await saveName();
 await type('AA19','=SUM(M38Numbers)');await values({AA19:'4'});
 await openNames();await page.locator('#sheet-defined-name-new').click();
 await page.locator('#sheet-defined-name').fill('M38Triple');
 await page.locator('#sheet-defined-name-source').fill('=LAMBDA(x,x*3)');
 await page.locator('#sheet-defined-name-comment').fill('Reusable triple');
 await saveName();
 await type('AB19','=M38Triple(4)');await values({AB19:'12'});
 await openNames();await page.locator('#sheet-defined-name-list').selectOption('1');
 assert.match(await page.locator('#sheet-defined-name-usage').textContent(),/1/);
 await page.locator('#sheet-defined-name').fill('M38TripleRenamed');await saveName();
 await go('AB19');assert.equal(await formula.inputValue(),'=M38TRIPLERENAMED(4)');await values({AB19:'12'});
 // M39: use the actual formula-audit ribbon and virtualized worksheet.
 const audit=page.locator('#sheet-audit-dialog');
 const openAudit=async mode=>{await (await revealControl(page,'#sheet-audit-'+mode)).click();await audit.waitFor({state:'visible'});};
 const closeAudit=async()=>{await page.locator('#sheet-audit-close').click();await audit.waitFor({state:'detached'});};
 await go('AA19');await openAudit('precedents');
 assert.ok(await audit.locator('[data-audit-address$="!AA1:AA2"]').count());
 await audit.locator('[data-audit-address$="!AA1:AA2"]').click();await audit.waitFor({state:'detached'});
 await page.waitForFunction(()=>document.querySelector('[data-address="AA1"]')?.classList.contains('sheet-audit-precedent'));
 await openAudit('dependents');assert.ok(await audit.locator('[data-audit-address$="!AA19"]').count());await closeAudit();
 await go('AA19');await page.waitForFunction(()=>document.querySelector('[data-address="AA19"]')?.classList.contains('sheet-audit-dependent'));
 await (await revealControl(page,'#sheet-audit-clear')).click();
 assert.equal(await page.locator('[data-address="AA19"]').evaluate(el=>el.classList.contains('sheet-audit-dependent')),false);
 await go('AB19');await openAudit('evaluate');
 await page.waitForFunction(()=>document.getElementById('sheet-audit-final')?.textContent?.includes('12'));
 assert.ok((await page.locator('#sheet-audit-position').textContent()).includes('/'));
 assert.equal(await page.locator('#sheet-audit-next').isEnabled(),true);
 const first=await page.locator('#sheet-audit-position').textContent();await page.locator('#sheet-audit-next').click();
 assert.notEqual(await page.locator('#sheet-audit-position').textContent(),first);
 await closeAudit();assert.equal(await formula.inputValue(),'=M38TRIPLERENAMED(4)');
 await type('AC19','=1/0');await values({AC19:'#DIV/0!'});
 await openAudit('errors');const issue=audit.locator('[data-audit-address$="!AC19"]');assert.ok((await issue.textContent()).includes('#DIV/0!'));
 await issue.click();await audit.waitFor({state:'detached'});assert.equal(await address.inputValue(),'AC19');
 // Name-aware structure editing is atomic and undoable. Insertion shifts the
 // native definition and callers; undo restores every existing verification fixture.
 const row=await revealControl(page,'#sheet-insert-rows');await row.click();
 await go('AA20');await values({AA20:'4',AB20:'12',AC20:'#DIV/0!'});
 await page.locator('#undo').click();await go('AB19');await values({AA19:'4',AB19:'12',AC19:'#DIV/0!'});
 // M40: actual rule authoring, dropdown, input hints, stop/warning/info alerts.
 const validation=page.locator('#sheet-validation-dialog');
 const openValidation=async()=>{await (await revealControl(page,'#sheet-validation-open')).click();await validation.waitFor({state:'visible'});};
 const saveValidation=async()=>{await page.locator('#sheet-validation-apply').click();await validation.waitFor({state:'detached'});};
 await go('AA21:AA22');await openValidation();
 await page.locator('#sheet-validation-type').selectOption('list');
 await page.locator('#sheet-validation-formula1').fill('Red,Blue');
 await page.locator('#sheet-validation-prompt-title').fill('Color');
 await page.locator('#sheet-validation-prompt').fill('Pick a color');
 await page.locator('#sheet-validation-error').fill('Choose Red or Blue');
 await saveValidation();
 await go('AA21');assert.match(await page.locator('#sheet-validation-prompt-display').textContent(),/Pick a color/);
 await page.locator('#sheet-validation-dropdown-open').click();await page.locator('#sheet-validation-choices').waitFor({state:'visible'});
 await page.locator('#sheet-validation-options').selectOption('1');await page.locator('#sheet-validation-choice-apply').click();
 await page.locator('#sheet-validation-choices').waitFor({state:'detached'});await values({AA21:'Blue'});
 await go('AA21');await formula.fill('Green');await formula.press('Enter');
 await page.waitForFunction(()=>document.querySelector('#message')?.textContent?.includes('Choose Red or Blue'));
 await values({AA21:'Blue'});await formula.press('Escape');
 await go('AB21:AB22');await openValidation();
 await page.locator('#sheet-validation-type').selectOption('whole');await page.locator('#sheet-validation-operator').selectOption('between');
 await page.locator('#sheet-validation-formula1').fill('1');await page.locator('#sheet-validation-formula2').fill('10');await saveValidation();
 await type('AB21','7');await values({AB21:'7'});
 await go('AB21');await formula.fill('7.5');await formula.press('Enter');await values({AB21:'7'});await formula.press('Escape');
 await go('AC21:AC22');await openValidation();
 await page.locator('#sheet-validation-type').selectOption('custom');await page.locator('#sheet-validation-formula1').fill('=AC21>0');await saveValidation();
 await type('AC22','5');await values({AC22:'5'});
 await go('AC22');await formula.fill('-3');await formula.press('Enter');await values({AC22:'5'});await formula.press('Escape');
 // Warning and information do not bypass Stop, and require explicit approval.
 await go('AD21');await openValidation();
 await page.locator('#sheet-validation-type').selectOption('whole');await page.locator('#sheet-validation-operator').selectOption('greaterThanOrEqual');await page.locator('#sheet-validation-formula1').fill('10');await page.locator('#sheet-validation-error-style').selectOption('warning');await saveValidation();
 await go('AD21');await formula.fill('5');
 const alert=page.locator('#sheet-validation-alert-dialog');
 await formula.press('Enter');await alert.waitFor({state:'visible'});await values({AD21:''});
 await page.locator('#sheet-validation-alert-cancel').click();await alert.waitFor({state:'detached'});await values({AD21:''});await formula.press('Escape');
 await go('AD21');await formula.fill('5');await formula.press('Enter');await alert.waitFor({state:'visible'});await page.locator('#sheet-validation-alert-accept').click();await alert.waitFor({state:'detached'});await values({AD21:'5'});
 await go('AE21');await openValidation();
 await page.locator('#sheet-validation-type').selectOption('list');await page.locator('#sheet-validation-formula1').fill('Yes,No');await page.locator('#sheet-validation-error-style').selectOption('information');await saveValidation();
 await go('AE21');await formula.fill('Maybe');await formula.press('Enter');await alert.waitFor({state:'visible'});await page.locator('#sheet-validation-alert-accept').click();await alert.waitFor({state:'detached'});await values({AE21:'Maybe'});
 // M41: advanced conditional formatting uses the real recalculation worker.
 for(const [cell,value]of [['AA24','0'],['AA25','25'],['AA26','50'],['AA27','75'],['AA28','100'],['AB24','Red'],['AB25','RED'],['AB26','Unique'],['AD24','1'],['AD25','2'],['AD26','3']])await type(cell,value);
 const cf=page.locator('#sheet-conditional-dialog');
 const openCF=async(range,kind)=>{await go(range);await (await revealControl(page,'#sheet-conditional-open')).click();await cf.waitFor({state:'visible'});if(kind)await page.locator('#sheet-conditional-type').selectOption(kind);};
 const applyCF=async()=>{await page.locator('#sheet-conditional-add').click();await cf.waitFor({state:'hidden'});};
 const bg=async(address,color)=>page.waitForFunction(({address,color})=>document.querySelector('[data-address="'+address+'"]')?.style.backgroundColor===color,{address,color});
 await openCF('AA24:AA28','colorScale');await applyCF();await go('AA24');await bg('AA24','rgb(248, 105, 107)');await bg('AA26','rgb(255, 235, 132)');
 await openCF('AA24:AA28','dataBar');await applyCF();await go('AA26');
 await page.waitForFunction(()=>Number(document.querySelector('[data-address="AA26"]')?.dataset.cfBar)===0.5);
 await openCF('AA24:AA28','iconSet');await page.locator('#sheet-conditional-icon-set').selectOption('3Arrows');await applyCF();await go('AA28');
 await page.waitForFunction(()=>document.querySelector('[data-address="AA28"]')?.dataset.cfIcon==='3Arrows:2');
 await openCF('AB24:AB26','duplicateValues');await page.locator('#sheet-conditional-color').fill('#ff0000');await applyCF();await go('AB24');await bg('AB24','rgb(255, 0, 0)');await bg('AB25','rgb(255, 0, 0)');
 await openCF('AB24:AB26','uniqueValues');await page.locator('#sheet-conditional-color').fill('#00ff00');await applyCF();await go('AB26');await bg('AB26','rgb(0, 255, 0)');
 await openCF('AD24:AD26','top10');await page.locator('#sheet-conditional-rank').fill('1');await page.locator('#sheet-conditional-bottom').check();await page.locator('#sheet-conditional-color').fill('#0000ff');await applyCF();await go('AD24');await bg('AD24','rgb(0, 0, 255)');
 await openCF('AC24:AC28','expression');await page.locator('#sheet-conditional-formula').fill('=$AA24>=50');await page.locator('#sheet-conditional-color').fill('#ffff00');await page.locator('#sheet-conditional-stop').check();await applyCF();await go('AC26');await bg('AC26','rgb(255, 255, 0)');await bg('AC28','rgb(255, 255, 0)');
 // Edit the stored rule, not its calculated cell styles.
 await openCF('AA24');await page.locator('#sheet-conditional-rules').selectOption('1');await page.locator('#sheet-conditional-stop-color-0').fill('#123456');await applyCF();await go('AA24');await bg('AA24','rgb(18, 52, 86)');
 await openCF('AA24');await page.locator('#sheet-conditional-rules').selectOption('7');await page.locator('#sheet-conditional-up').click();await cf.waitFor({state:'hidden'});await go('AC26');await bg('AC26','rgb(255, 255, 0)');
 // M42: a genuine local-source native PivotTable on a separate worksheet.
 const originalSheet=await page.locator('.sheet-tabs [aria-selected="true"]').getAttribute('data-sheet-id');
 await page.locator('#sheet-add').click();const sourceSheet=await page.locator('.sheet-tabs [aria-selected="true"]').getAttribute('data-sheet-id');
 await go('A1');await scroll.evaluate(node=>{const data=new DataTransfer();data.setData('text/plain','Region\tProduct\tAmount\tYear\nEast\tA\t10\t2025\nWest\tA\t20\t2025\nEast\tB\t30\t2025\nEast\tA\t40\t2026\nWest\tB\t50\t2026');node.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));});
 await values({A1:'Region',C6:'50'});
 const pivotDialog=page.locator('#sheet-pivot-dialog');
 const openPivot=async()=>{await (await revealControl(page,'#sheet-pivot-open')).click();await pivotDialog.waitFor({state:'visible'});};
 const savePivot=async()=>{await page.locator('#sheet-pivot-apply').click();await pivotDialog.waitFor({state:'detached'});};
 await go('A1:D6');await openPivot();
 await page.locator('#sheet-pivot-rows').selectOption('0');await page.locator('#sheet-pivot-columns').selectOption('1');await page.locator('#sheet-pivot-values').selectOption('2');
 await savePivot();
 const reportSheet=await page.locator('.sheet-tabs [aria-selected="true"]').getAttribute('data-sheet-id');
 await go('D5');await values({B3:'50',C3:'30',D5:'150'});assert.equal(await formula.evaluate(input=>input.readOnly),true);
 assert.equal(await page.locator('[data-address="D5"]').getAttribute('aria-readonly'),'true');
 const selectSheet=async id=>{await page.locator('.sheet-tabs [data-sheet-id="'+id+'"]').click();};
 await selectSheet(sourceSheet);await type('C2','110');await selectSheet(reportSheet);await go('D5');await values({B3:'150',D5:'250'});
 await page.locator('#undo').click();await selectSheet(reportSheet);await go('D5');await values({D5:'150'});
 await openPivot();await page.locator('#sheet-pivot-filter').selectOption('3');await page.locator('#sheet-pivot-filter-value').selectOption('0');await page.locator('#sheet-pivot-aggregate').selectOption('average');await savePivot();
 await go('D7');await values({A1:'Year',B1:'2025',D7:'20'});
 await (await revealControl(page,'#sheet-pivot-refresh')).click();await go('D7');await values({D7:'20'});
 await type('F10','=GETPIVOTDATA("Amount",A3)');
 await type('F11','=GETPIVOTDATA("Amount",A3,"Region","East","Product","A")');
 await go('F10:F11');await values({F10:'20',F11:'10'});

 // M43: actual advanced chart authoring and grid overlays, using the literal
 // pivot source sheet (not the pivot-owned report).
 await selectSheet(sourceSheet);
 const chartDialog=page.locator('#sheet-chart-dialog');
 const openChart=async(range,kind,anchor,title)=>{
  await go(range);await (await revealControl(page,'#sheet-chart-open')).click();await chartDialog.waitFor({state:'visible'});
  await page.locator('#sheet-chart-type').selectOption(kind);await page.locator('#sheet-chart-anchor').fill(anchor);
  await page.locator('#sheet-chart-title').fill(title);
 };
 const addChart=async()=>{await page.locator('#sheet-chart-add').click();await chartDialog.waitFor({state:'hidden'});};
 const overlay=kind=>page.locator('.sheets-chart[data-chart-type="'+kind+'"]');
 await openChart('B1:D6','combo','H1','Revenue and year');
 await page.locator('#sheet-chart-secondary').check();
 await page.locator('#sheet-chart-y-title').fill('Revenue');
 await page.locator('#sheet-chart-secondary-title').fill('Year');
 await page.locator('#sheet-chart-y-min').fill('0');await page.locator('#sheet-chart-y-max').fill('100');
 await page.locator('#sheet-chart-secondary-min').fill('2020');await page.locator('#sheet-chart-secondary-max').fill('2030');
 await page.locator('#sheet-chart-legend').selectOption('bottom');await page.locator('#sheet-chart-labels').check();
 await page.locator('#sheet-chart-series-color-0').fill('#0066cc');
 await addChart();await go('H1');await overlay('combo').waitFor();
 assert.equal(await overlay('combo').locator('[data-chart-title]').textContent(),'Revenue and year');
 assert.ok(await overlay('combo').locator('[data-chart-secondary-axis]').count());
 assert.ok(await overlay('combo').locator('[data-chart-line]').count());assert.ok(await overlay('combo').locator('[data-chart-value-label]').count());
 await overlay('combo').dblclick({position:{x:20,y:20}});await chartDialog.waitFor({state:'visible'});
 await page.locator('#sheet-chart-title').fill('Revenue comparison');await page.locator('#sheet-chart-width').fill('600');
 await page.locator('#sheet-chart-change-kind').click();await chartDialog.waitFor({state:'hidden'});
 await go('H1');await overlay('combo').waitFor();assert.equal(await overlay('combo').locator('[data-chart-title]').textContent(),'Revenue comparison');
 await openChart('B1:C6','bar','H16','Horizontal');await addChart();await go('H16');await overlay('bar').waitFor();assert.ok(await overlay('bar').locator('rect[data-chart-point]').count());
 await openChart('B1:C6','area','H31','Area');await addChart();await go('H31');await overlay('area').waitFor();assert.ok(await overlay('area').locator('[data-chart-area]').count());
 await openChart('B1:C6','doughnut','H46','Share');await page.locator('#sheet-chart-hole-size').fill('65');await addChart();await go('H46');await overlay('doughnut').waitFor();
 assert.equal(await overlay('doughnut').locator('svg').getAttribute('data-chart-hole-size'),'65');
 await openChart('C1:D6','scatter','H61','XY');await page.locator('#sheet-chart-x-min').fill('0');await page.locator('#sheet-chart-x-max').fill('100');await addChart();await go('H61');await overlay('scatter').waitFor();assert.ok(await overlay('scatter').locator('circle[data-chart-point]').count()>=5);
 // M45: all seven advanced data tools, real preview/apply transactions.
 await page.locator('#sheet-add').click();
 const advancedSheet=await page.locator('.sheet-tabs [aria-selected="true"]').getAttribute('data-sheet-id');
 const putBlock=async(addr,text)=>{await go(addr);await scroll.evaluate((node,text)=>{const data=new DataTransfer();data.setData('text/plain',text);node.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));},text);};
 const advanced=page.locator('#sheet-advanced-data-dialog');
 const openAdvanced=async(addr,mode)=>{await go(addr);await page.waitForFunction(()=>{const root=document.querySelector('#sheets-workspace');return root?.dataset.calculating==='false'&&Number(root.dataset.calculatedRevision)>=0;});await (await revealControl(page,'#sheet-advanced-'+mode+'-open')).click();await advanced.waitFor({state:'visible'});};
 const applyAdvanced=async()=>{
   await page.locator('#sheet-advanced-preview-button').click();
   const status=await page.locator('#sheet-advanced-status').textContent();
   assert.equal(await page.locator('#sheet-advanced-apply').isEnabled(),true,status);
   assert.ok(await advanced.locator('.sheet-advanced-preview table td').count()>0);
   await page.locator('#sheet-advanced-apply').click();await advanced.waitFor({state:'detached'});
 };
 await type('A1',"'001,East");await type('A2',"'002,West");await openAdvanced('A1:A2','split');await applyAdvanced();await go('A1');await values({A1:'001',B1:'East',A2:'002',B2:'West'});
 await page.locator('#undo').click();await go('A1');await values({A1:'001,East',B1:''});await page.locator('#redo').click();await go('A1');await values({A1:'001',B1:'East'});
 await putBlock('A4','ID\tName\na\tFirst\nA\tDuplicate\nb\tOther');await openAdvanced('A4:B7','duplicates');await page.locator('#sheet-advanced-keys').fill('A');await applyAdvanced();await go('A4');await values({A5:'a',B5:'First',A6:'b',B6:'Other',A7:''});
 await type('A9',"'  A    B ");await openAdvanced('A9','clean');await applyAdvanced();await go('A9');await values({A9:'A B'});
 await putBlock('A11','Alice Smith\tAlice\nBob Jones\tBob\nCarol White');await openAdvanced('A11:A13','flash');await applyAdvanced();await go('A13');await values({B13:'Carol'});
 await putBlock('A15','Name\tAmount\n10\t20\nName\tAmount\n30\t40');await openAdvanced('A15:B16','consolidate');
 await page.locator('#sheet-advanced-source-sheet-1').selectOption(advancedSheet);await page.locator('#sheet-advanced-source-range-1').fill('A17:B18');await page.locator('#sheet-advanced-header-row').check();await page.locator('#sheet-advanced-destination').fill('D15');await applyAdvanced();await go('D16');await values({D16:'40',E16:'60'});
 await putBlock('A21','2\t3\t=A21*B21');await go('C21');await values({C21:'6'});
 await openAdvanced('C21','goal');await page.locator('#sheet-advanced-input').fill('A21');await page.locator('#sheet-advanced-wanted').fill('30');await page.locator('#sheet-advanced-upper').fill('20');await applyAdvanced();await go('C21');await values({A21:'10',B21:'3',C21:'30'});
 await openAdvanced('C21','simulate');await page.locator('#sheet-advanced-input').fill('A21');await page.locator('#sheet-advanced-values').fill('2,4');await page.locator('#sheet-advanced-two-inputs').check();await page.locator('#sheet-advanced-second').fill('B21');await page.locator('#sheet-advanced-second-values').fill('3,5');await page.locator('#sheet-advanced-destination').fill('A23');await applyAdvanced();await go('C25');await values({C25:'20',A21:'10',B21:'3',C21:'30'});
 // M44: real transaction authority, cell locks, hidden formulas and password dialogs.
 await page.locator('#sheet-add').click();
 const protectedSheet=await page.locator('.sheet-tabs [aria-selected="true"]').getAttribute('data-sheet-id');
 await type('A1','10');await type('B1','=A1*2');await type('C1','3');await go('A1');
 const cellProtection=page.locator('#sheet-cell-protection-dialog');
 await (await revealControl(page,'#sheet-cell-protection')).click();await cellProtection.waitFor({state:'visible'});
 await page.locator('#sheet-protection-locked').uncheck();await page.locator('#sheet-cell-protection-apply').click();await cellProtection.waitFor({state:'detached'});
 await go('B1');await (await revealControl(page,'#sheet-cell-protection')).click();await cellProtection.waitFor({state:'visible'});
 await page.locator('#sheet-protection-hidden').check();await page.locator('#sheet-cell-protection-apply').click();await cellProtection.waitFor({state:'detached'});
 const protection=page.locator('#sheet-protection-dialog');
 const openProtection=async id=>{await (await revealControl(page,id)).click();await protection.waitFor({state:'visible'});};
 const applyProtection=async()=>{await page.locator('#sheet-protection-apply').click();await protection.waitFor({state:'detached'});};
 const protectSheet=async()=>{await openProtection('#sheet-protect');await page.locator('#sheet-protection-password').fill('abc');await page.locator('#sheet-protection-confirm').fill('abc');
  await page.locator('#sheet-protection-range-name').fill('Input');await page.locator('#sheet-protection-range').fill('A2:B2');await page.locator('#sheet-protection-range-add').click();await applyProtection();};
 await protectSheet();await go('B1');await values({B1:'20'});assert.equal(await formula.inputValue(),'');assert.equal(await formula.evaluate(e=>e.readOnly),true);
 assert.equal(await page.locator('[data-address="B1"]').getAttribute('aria-readonly'),'true');
 await go('A1');assert.equal(await formula.evaluate(e=>e.readOnly),false);await type('A1','25');await values({A1:'25',B1:'50'});
 await go('A2');await type('A2','7');await values({A2:'7'});
 await go('A1');await scroll.evaluate(node=>{const data=new DataTransfer();data.setData('text/plain','99\t999');node.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));});
 await values({A1:'25',B1:'50'});
 await openProtection('#sheet-protect');await page.locator('#sheet-protection-password').fill('wrong');await page.locator('#sheet-protection-apply').click();assert.equal(await protection.isVisible(),true);
 await page.locator('#sheet-protection-password').fill('abc');await applyProtection();await go('B1');assert.equal(await formula.inputValue(),'=A1*2');await protectSheet();
 await openProtection('#sheet-workbook-protect');await page.locator('#sheet-protection-password').fill('xyz');await page.locator('#sheet-protection-confirm').fill('xyz');await applyProtection();
 assert.equal(await page.locator('#sheet-add').isDisabled(),true);
 await openProtection('#sheet-workbook-protect');await page.locator('#sheet-protection-password').fill('xyz');await applyProtection();assert.equal(await page.locator('#sheet-add').isEnabled(),true);
 await openProtection('#sheet-workbook-protect');await page.locator('#sheet-protection-password').fill('xyz');await page.locator('#sheet-protection-confirm').fill('xyz');await applyProtection();
 await selectSheet(originalSheet);





 return {scope:'native array spill and ghost formula, read-only children, statistics, shrink undo/redo, blocker recovery, spill references, LET/LAMBDA and sorted binary lookup',anchors:['AA1','AA4'],formulas:['AC1','AC3','AC4','AC5']};
}

export function verifySavedM34DynamicArrays(document){
 verifySavedM48Functions(document);
 verifySavedM49Volatile(document);
 verifySavedM50StatFin(document);
 verifySavedM52Statistics(document);
 verifySavedM52Matrix(document);
 verifySavedM52Finance(document);
 verifySavedM52Utility(document);
 verifySavedM52Engineering(document);
 verifySavedM52TextPivot(document);
 verifySavedM52OddCoupon(document);
 verifySavedM52LinksXml(document);
 const sheet=document.sheets.find(sheet=>sheet.cells['1:27']?.value.source==='=SEQUENCE(2,2)');
 assert.ok(sheet,'Saved workbook retains its dynamic array anchor');
 const advanced=document.sheets.find(s=>s.cells['21:3']?.value.source==='=A21*B21');
 assert.ok(advanced,'Saved workbook retains advanced data outputs');
 assert.deepEqual(advanced.cells['1:1'].value,{kind:'string',value:'001'});
 assert.deepEqual(advanced.cells['1:2'].value,{kind:'string',value:'East'});
 assert.deepEqual(advanced.cells['6:2'].value,{kind:'string',value:'Other'});
 assert.equal(advanced.cells['7:1'],undefined);
 assert.deepEqual(advanced.cells['9:1'].value,{kind:'string',value:'A B'});
 assert.deepEqual(advanced.cells['13:2'].value,{kind:'string',value:'Carol'});
 assert.deepEqual(advanced.cells['16:5'].value,{kind:'number',value:60});
 assert.deepEqual(advanced.cells['21:1'].value,{kind:'number',value:10});
 assert.deepEqual(advanced.cells['25:3'].value,{kind:'number',value:20});

 const protectedSheet=document.sheets.find(s=>s.protection?.passwordHash==='CC1A');
 assert.ok(protectedSheet,'Saved workbook retains protected worksheet');
 assert.ok(document.protection?.passwordHash);
 assert.deepEqual(protectedSheet.cells['1:1'].protection,{locked:false});
 assert.deepEqual(protectedSheet.cells['1:2'].protection,{hidden:true});
 assert.deepEqual(protectedSheet.cells['1:1'].value,{kind:'number',value:25});
 assert.deepEqual(protectedSheet.cells['2:1'].value,{kind:'number',value:7});
 assert.equal(protectedSheet.cells['1:2'].value.source,'=A1*2');
 assert.equal(protectedSheet.protection.editableRanges[0].name,'Input');

 const report=document.sheets.find(s=>s.pivot?.name==='PivotTable1');
 assert.ok(report,'Native saved file must retain its PivotTable definition');
 assert.equal(report.cells['10:6']?.value.source,'=GETPIVOTDATA("Amount",A3)');
 assert.equal(report.cells['11:6']?.value.source,'=GETPIVOTDATA("Amount",A3,"Region","East","Product","A")');
 assert.equal(report.pivot.aggregate,'average');assert.equal(report.pivot.filterField,3);assert.deepEqual(report.pivot.filterValue,{kind:'number',value:2025});
 const source=document.sheets.find(s=>s.id===report.pivot.sourceSheetId);
 assert.deepEqual(source.charts?.map(c=>c.kind),['combo','bar','area','doughnut','scatter']);
 assert.equal(source.charts[0].title,'Revenue comparison');assert.equal(source.charts[0].anchor.width,600*9525);
 assert.deepEqual(source.charts[0].secondaryAxis,{title:'Year',minimum:2020,maximum:2030});
 assert.equal(source.charts[0].series[0].color,'0066CC');
 assert.equal(source.charts[0].dataLabels,true);
 assert.equal(source.charts[3].holeSize,65);assert.equal(source.charts[4].xAxis.maximum,100);

 assert.deepEqual(report.cells['7:4']?.value,{kind:'number',value:20});
 assert.equal(sheet.conditionalRules?.length,7);
 assert.deepEqual(sheet.conditionalRules?.map(r=>r.type),['colorScale','dataBar','iconSet','duplicateValues','uniqueValues','expression','top10']);
 assert.deepEqual(sheet.conditionalRules?.[0]?.colors[0],{kind:'rgba',red:18,green:52,blue:86,alpha:255});
 assert.equal(sheet.conditionalRules?.[5]?.formula,'=$AA24>=50');
 assert.equal(sheet.conditionalRules?.[5]?.stopIfTrue,true);
 assert.equal(sheet.conditionalRules?.[6]?.bottom,true);
 assert.equal(sheet.cells['26:29'],undefined,'Conditional formatting must not materialize blank source cells');
 assert.equal(sheet.dataValidations?.length,5);
 assert.equal(sheet.dataValidations?.[0]?.formula1,'="Red,Blue"');
 assert.equal(sheet.dataValidations?.[0]?.prompt,'Pick a color');
 assert.equal(sheet.dataValidations?.[2]?.formula1,'=AC21>0');
 assert.equal(sheet.dataValidations?.[3]?.errorStyle,'warning');
 assert.equal(sheet.dataValidations?.[4]?.errorStyle,'information');
 assert.deepEqual(sheet.cells['21:27']?.value,{kind:'string',value:'Blue'});
 assert.deepEqual(sheet.cells['21:28']?.value,{kind:'number',value:7});
 assert.deepEqual(sheet.cells['22:29']?.value,{kind:'number',value:5});
 assert.deepEqual(sheet.cells['21:30']?.value,{kind:'number',value:5});
 assert.deepEqual(sheet.cells['21:31']?.value,{kind:'string',value:'Maybe'});

 assert.ok(document.definedNames?.some(d=>d.name==='M38Numbers'&&d.source.includes('$AA$1:$AA$2')));
 assert.deepEqual(document.definedNames?.find(d=>d.name==='M38TripleRenamed'),{name:'M38TripleRenamed',source:'=LAMBDA(x,x*3)',comment:'Reusable triple'});
 for(const [key,source] of Object.entries({
  '1:27':'=SEQUENCE(2,2)','4:27':'=SEQUENCE(2,2,10)','1:29':'=SUM(AA1#)',
  '3:29':'=LET(total,SUM(AA1#),total*2)','4:29':'=LAMBDA(amount,amount+1)(5)',
  '5:29':'=XLOOKUP(3,AA1:AA2,AB1:AB2,"",0,2)',
  '7:27':'=TAKE(SEQUENCE(3,2),-2)','7:29':'=MAP(AA7#,LAMBDA(x,x*2))',
  '7:31':'=REDUCE(0,AC7#,LAMBDA(acc,item,acc+item))','10:27':'=MAKEARRAY(2,2,LAMBDA(rr,cc,rr*cc))',
  '13:27':'=SCAN(0,AA10#,LAMBDA(acc,item,acc+item))','13:29':'=BYROW(AA13#,LAMBDA(items,SUM(items)))',
  '16:27':'=PMT(0,4,100)','16:28':'=DEC2BIN(10,5)','16:29':'=PERCENTILE.INC(AA1#,0.5)',
  '16:30':'=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,7))','16:31':'=BITOR(6,1)',
  '17:27':'=IRR({-100;110})','17:28':'=GCD(24,36)','17:29':'=DSUM(AH1:AJ4,"Amount",AL1:AM2)','17:30':'=NORM.S.DIST(0,TRUE)','17:31':'=TEXTJOIN("-",TRUE,{"A";"B";"C"})','19:27':'=SUM(M38Numbers)','19:28':'=M38TRIPLERENAMED(4)','19:29':'=1/0'
 })){
  assert.equal(sheet.cells[key]?.value.kind,'formula',key);assert.equal(sheet.cells[key].value.source,source,key);
 }
 for(const key of ['1:28','2:27','2:28','4:28','5:27','5:28','7:28','8:27','8:28','7:30','8:29','8:30','10:28','11:27','11:28','13:28','14:27','14:28','14:29']){
  const cell=sheet.cells[key];assert.ok(!cell||cell.value.kind==='blank','Derived spill value must not become a stored source cell: '+key);
 }
}
