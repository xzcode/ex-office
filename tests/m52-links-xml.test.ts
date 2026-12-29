// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {safeExternalUrl} from '@office-ex/contracts';
import {WorkbookCalculator,availableFormulaFunctions,BIFF8_FUNCTION_IDS,formulaToXlsx,formulaFromXlsx,formulaFunctionInfo,resolveHyperlink,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {validateCatalogs} from '@office-ex/i18n';
import {assertIpcArity,parseWebLink} from '../apps/desktop/src/ipc-policy.js';
import {M52_LINKS_FUNCTIONS} from '../packages/sheets/src/m52-links-catalog.js';
const n=(value:number)=>({kind:'number' as const,value});
const s=(value:string)=>({kind:'string' as const,value});
const e=(value:'#VALUE!'|'#N/A'|'#NUM!'|'#DIV/0!')=>({kind:'error' as const,value});
const f=(source:string):CellValue=>({kind:'formula',source});
const xml=(source:string,path:string)=>'=FILTERXML("'+source.replaceAll('"','""')+'","'+path.replaceAll('"','""')+'")';
test('M52h rounding alias, actual automatic recalculation info and catalog',()=>{
 assert.equal(availableFormulaFunctions().length,480);assert.equal(Object.keys(BIFF8_FUNCTION_IDS).length,229);
 for(const item of M52_LINKS_FUNCTIONS){assert.equal(formulaFunctionInfo(item.name)?.example,item.example);assert.equal(formulaFromXlsx(formulaToXlsx(item.example)),item.example);}
 const d=createDocument('sheets','links-xml'),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 for(const [source,expected]of [['=ECMA.CEILING(7,2)',n(8)],['=ECMA.CEILING(-7,2)',n(-6)],['=ECMA.CEILING(-7,-2)',n(-8)],['=ECMA.CEILING(2,0)',n(0)],['=ECMA.CEILING(2,-1)',e('#NUM!')],['=INFO("recalc")',s('Automatic')],['=INFO("memavail")',e('#N/A')],['=INFO("bad")',e('#VALUE!')]] as const)assert.deepEqual(r.evaluate(id,source).value,expected,source);
 assert.equal(r.evaluate(id,'=INFO("directory")').state,'unsupported');assert.equal(r.evaluate(id,'=INFO("release")').state,'unsupported');
 assert.equal(formulaToXlsx('=ECMA.CEILING(7,2)'),'=ECMA.CEILING(7,2)');validateCatalogs();
});
test('M52h hyperlinks evaluate labels without side effects and retain exact typed target only at root',()=>{
 const d=createDocument('sheets','hyperlinks'),sh=d.sheets[0]!;
 d.sheets.push({id:'other',name:'Other Sheet',cells:{},rows:{},columns:{},merges:[]});
 d.definedNames=[{name:'Destination',source:"='Other Sheet'!$C$7"}];
 sh.cells['1:1']={value:s('#B3')};
 sh.cells['2:1']={value:f('=HYPERLINK(A1,"Go")')};
 sh.cells['3:1']={value:f('=HYPERLINK("#Destination",42)')};
 sh.cells['4:1']={value:f('=HYPERLINK("https://example.com/a?b=1","Website")')};
 sh.cells['5:1']={value:f('=HYPERLINK("file:///etc/passwd","Unsafe")')};
 sh.cells['6:1']={value:f('=HYPERLINK("#A1","Hidden")'),protection:{hidden:true}};
 sh.cells['7:1']={value:f('=IF(TRUE,HYPERLINK("#B3","Nested"),"")')};
 sh.protection={};
 const calc=new WorkbookCalculator(),r=calc.calculate(d);
 assert.deepEqual(r.get(sh.id,2,1).hyperlink,{kind:'cell',sheetId:sh.id,row:3,column:2});
 assert.deepEqual(r.get(sh.id,2,1).value,s('Go'));
 assert.deepEqual(r.get(sh.id,3,1).hyperlink,{kind:'cell',sheetId:'other',row:7,column:3});
 assert.deepEqual(r.get(sh.id,3,1).value,n(42));
 assert.deepEqual(r.get(sh.id,4,1).hyperlink,{kind:'web',url:'https://example.com/a?b=1'});
 assert.equal(r.get(sh.id,5,1).hyperlink,undefined);assert.deepEqual(r.get(sh.id,5,1).value,s('Unsafe'));
 assert.equal(r.get(sh.id,6,1).hyperlink,undefined);assert.equal(r.get(sh.id,7,1).hyperlink,undefined);
 assert.equal(resolveHyperlink(d,sh.id,'#SUM(A1)'),undefined);
 assert.equal(resolveHyperlink(d,sh.id,'#[other.xlsx]Data!A1'),undefined);
 assert.deepEqual(resolveHyperlink(d,sh.id,"#'Other Sheet'!D9"),{kind:'cell',sheetId:'other',row:9,column:4});
 const changed=structuredClone(d);changed.sheets[0]!.cells['1:1']={value:s('#C4')};
 assert.deepEqual(calc.calculate(changed).get(sh.id,2,1).hyperlink,{kind:'cell',sheetId:sh.id,row:4,column:3});
 const worker=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,0)));
 assert.deepEqual(new WorkbookCalculator().calculate(worker.document).get(sh.id,3,1).hyperlink,r.get(sh.id,3,1).hyperlink);
 assert.equal(new WorkbookCalculator().calculate(worker.document).get(sh.id,6,1).hyperlink,undefined);
});
test('M52h web activation rejects credentials, controls, shell/file/custom schemes and malformed input',()=>{
 for(const bad of ['javascript:alert(1)','file:///tmp/test','data:text/html,hi','mailto:a@example.com','https://user:pass@example.com','https://example.com\\@evil.test','https://example.com/\nfoo','https://example.com/\u202E','//example.com','https://','https://example.com/a b',{},null]){
  assert.equal(safeExternalUrl(bad),undefined,String(bad));assert.throws(()=>parseWebLink(bad),{code:'unsafe'});
 }
 assert.equal(parseWebLink('HTTPS://EXAMPLE.COM'),'https://example.com/');
 assert.doesNotThrow(()=>assertIpcArity('office:open-web-link',['https://example.com/']));
 assert.throws(()=>assertIpcArity('office:open-web-link',['https://example.com/','extra']),{code:'invalid'});
});
test('M52h FILTERXML ordered descendant selection, predicates, attributes, text, entities and numeric cells',()=>{
 const d=createDocument('sheets','xml'),id=d.sheets[0]!.id,r=new WorkbookCalculator().calculate(d);
 const source='<r><group><v key="first">one</v><v key="second">2</v></group><v key="last">three &amp; four</v></r>';
 const expect=(path:string,values:CellValue[])=>{const result=r.evaluate(id,xml(source,path));assert.equal(result.state,'valid',path);assert.deepEqual(result.array?.values,values,path);};
 expect('//v',[s('one'),n(2),s('three & four')]);expect('/r/group/v[2]',[n(2)]);
 expect('//v[@key="second"]',[n(2)]);expect('//v/@key',[s('first'),s('second'),s('last')]);expect('/r/group/v/text()',[s('one'),n(2)]);
 expect('//v[1]',[s('one'),s('three & four')]);expect('/r/*',[s('one2'),s('three & four')]);
 assert.deepEqual(r.evaluate(id,xml('<r>&#x4e2d;<![CDATA[<&]]></r>','/r')).value,s('中<&'));
 assert.deepEqual(r.evaluate(id,xml('<r><v>1.25</v></r>','//v')).value,n(1.25));
 for(const bad of ['<r><x></r>','<r>&unknown;</r>','<r/><r/>','<r a="1" a="2"/>','<!DOCTYPE r [<!ENTITY secret SYSTEM "file:///etc/passwd">]><r>&secret;</r>','<r>\u0001</r>'])assert.deepEqual(r.evaluate(id,xml(bad,'/r')).value,e('#VALUE!'),bad);
 assert.deepEqual(r.evaluate(id,xml('<r/>','/r/missing')).value,e('#VALUE!'));
 assert.equal(r.evaluate(id,xml('<r xmlns="urn:test"/>','/r')).state,'unsupported');
 assert.equal(r.evaluate(id,xml('<r><v>1</v></r>','count(//v)')).state,'unsupported');
});
test('M52h native XLSX dynamic XML and hyperlink metadata; legacy HYPERLINK and INFO cache',()=>{
 const d=createDocument('sheets','xml-native'),sh=d.sheets[0]!;
 sh.cells['1:1']={value:f('=HYPERLINK("#C4","Target")')};
 sh.cells['2:1']={value:f('=INFO("recalc")')};
 sh.cells['4:1']={value:f(xml('<r><v>one</v><v>two</v></r>','//v'))};
 const bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId),cache=new Map(o.cachedValues);
 assert.deepEqual(cache.get(sh.id+'!1:1'),s('Target'));assert.deepEqual(cache.get(sh.id+'!2:1'),s('Automatic'));
 assert.equal(o.document.sheets[0]!.cells['5:1'],undefined);assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 assert.deepEqual(new WorkbookCalculator().calculate(o.document).get(sh.id,1,1).hyperlink,{kind:'cell',sheetId:sh.id,row:4,column:3});
 const legacy=createDocument('sheets','legacy-links'),ls=legacy.sheets[0]!;
 ls.cells['1:1']=sh.cells['1:1']!;ls.cells['2:1']=sh.cells['2:1']!;
 const reopened=openLegacyXls(writeLegacyXls(legacy),legacy.documentId),old=new Map(reopened.cachedValues);
 assert.deepEqual(old.get(ls.id+'!1:1'),s('Target'));assert.deepEqual(old.get(ls.id+'!2:1'),s('Automatic'));
});
