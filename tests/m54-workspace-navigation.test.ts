// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {nextRibbonOffset,rankCommand} from '../packages/ui/src/ribbon-navigation.js';
import {validateCatalogs,availableLocales,message} from '@office-ex/i18n';
test('M54 ribbon paging clamps, aligns a nearby group and traverses oversized groups',()=>{
 assert.equal(nextRibbonOffset(0,500,1700,true,[0,400,900]),400);
 assert.equal(nextRibbonOffset(400,500,1700,true,[0,400,900]),900);
 assert.equal(nextRibbonOffset(0,500,1000,false,[0,300]),0);
 assert.equal(nextRibbonOffset(700,500,1200,true,[0,500]),700);
 assert.equal(nextRibbonOffset(600,500,1700,false,[0,140,400]),140);
 assert.equal(nextRibbonOffset(0,40,400,true,[0,40,80]),40);
 assert.equal(nextRibbonOffset(0,500,300,true,[0]),0);
});
test('M54 command search prefers labels to groups and IDs, supports normalized Unicode, and keeps local state preferences',()=>{
 const a={label:'Font size',group:'Home · Font',tab:'home',id:'sheet-font-size'},b={label:'Font',group:'Home · Font size',tab:'home',id:'font-family'};
 assert.ok(rankCommand(a,'font size','home',[])>rankCommand(b,'font size','home',[]));
 assert.ok(rankCommand(a,'Ｆｏｎｔ','home',[])>0);
 assert.ok(rankCommand(a,'sheet font size','home',[])>0);
 assert.equal(rankCommand(a,'missing','home',[]),-Infinity);
 assert.ok(rankCommand(a,'','home',[a.id])>rankCommand(a,'','home',[]));
 validateCatalogs();
 for(const locale of availableLocales())for(const key of ['documentSwitcher','ribbonPreviousCommands','ribbonNextCommands','sheetFormulaExpand','sheetFormulaCollapse','sheetSwitcher'] as const)assert.ok(message(locale,key).trim());
});
