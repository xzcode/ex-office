// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,type CellValue,type SheetsDocument} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,formulaFunctionInfo,formulaFromXlsx,formulaToXlsx,BIFF8_FUNCTION_IDS,createPivotTable,updatePivotTable,removePivotTable,preparePivotEdit,setCells,createCalculationUpdate,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate,type PivotLayout} from '@office-ex/sheets';
import {writeSheetsXlsx,openSheetsXlsx,saveSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls} from '@office-ex/format-service';
import {M52_TEXT_PIVOT_FUNCTIONS} from '../packages/sheets/src/m52-text-pivot-catalog.js';
const num=(value:number)=>({kind:'number' as const,value});
const str=(value:string)=>({kind:'string' as const,value});
const fx=(source:string):CellValue=>({kind:'formula',source});
const err=(value:'#REF!'|'#VALUE!'|'#N/A')=>({kind:'error' as const,value});
const widthCases:readonly [string,string][]=[
 ['=ASC("ＡＢＣ１２３　カタカナガパヴ。")','ABC123 ｶﾀｶﾅｶﾞﾊﾟｳﾞ｡'],
 ['=JIS("ABC123 ｶﾀｶﾅｶﾞﾊﾟｳﾞ｡")','ＡＢＣ１２３　カタカナガパヴ。'],
 ['=DBCS("ABCｶﾀｶﾅ")','ＡＢＣカタカナ'],
 ['=ASC("エクセル")','ｴｸｾﾙ'],
 ['=ASC("①éﬁ汉字😀")','①éﬁ汉字😀'],
 ['=JIS("①éﬁ汉字😀")','①éﬁ汉字😀'],
 ['=BAHTTEXT(1234)','หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'],
 ['=BAHTTEXT(0)','ศูนย์บาทถ้วน'],
 ['=BAHTTEXT(-320)','ลบสามร้อยยี่สิบบาทถ้วน'],
 ['=BAHTTEXT(21.25)','ยี่สิบเอ็ดบาทยี่สิบห้าสตางค์'],
 ['=BAHTTEXT(0.5)','ห้าสิบสตางค์'],
 ['=BAHTTEXT(1000001)','หนึ่งล้านเอ็ดบาทถ้วน'],
 ['=BAHTTEXT(1.005)','หนึ่งบาทหนึ่งสตางค์'],
 ['=BAHTTEXT(9.999)','สิบบาทถ้วน'],
];
const byteCases:readonly [string,CellValue][]=[
 ['=LENB("Excel")',num(5)],['=LEFTB("Excel",2)',str('Ex')],['=RIGHTB("Excel",2)',str('el')],
 ['=MIDB("Excel",2,3)',str('xce')],['=FINDB("c","Excel")',num(3)],['=SEARCHB("C","Excel")',num(3)],
 ['=REPLACEB("Excel",1,2,"A")',str('Acel')],['=SEARCHB("c?l","Excel")',num(3)],
 ['=SEARCHB("~*","a*b")',num(2)],['=LEFTB("Excel")',str('E')],
 ['=RIGHTB("Excel",0)',str('')],['=MIDB("abc",4,2)',str('')],
 ['=FINDB("C","Excel")',err('#VALUE!')],['=LEFTB("a",-1)',err('#VALUE!')],
 ['=MIDB("a",0,1)',err('#VALUE!')],['=REPLACEB("a",1,-1,"b")',err('#VALUE!')],
];
test('M52f Japanese width/Thai currency and locale-independent legacy byte text profile',()=>{
 const d=createDocument('sheets','text-pivot'),s=d.sheets[0]!,r=new WorkbookCalculator().calculate(d);
 assert.equal(availableFormulaFunctions().length,468);assert.equal(Object.keys(BIFF8_FUNCTION_IDS).length,227);
 for(const f of M52_TEXT_PIVOT_FUNCTIONS){assert.equal(formulaFunctionInfo(f.name)?.example,f.example);assert.equal(formulaFromXlsx(formulaToXlsx(f.example)),f.example);}
 for(const [source,expected]of widthCases)assert.deepEqual(r.evaluate(s.id,source).value,str(expected),source);
 for(const [source,expected]of byteCases)assert.deepEqual(r.evaluate(s.id,source).value,expected,source);
 for(const source of ['=LENB("中文")','=LEFTB("中文",1)','=SEARCHB("文","中文")','=REPLACEB("ab",1,1,"中")','=BAHTTEXT(1e12)'])assert.equal(r.evaluate(s.id,source).state,'unsupported',source);
 assert.deepEqual(r.evaluate(s.id,'=ASC({"Ａ","Ｂ"})').array?.values,[str('A'),str('B')]);
});
test('M52f CELL source-based address, row, column, type and contents without inventing host metadata',()=>{
 const d=createDocument('sheets','cell-info'),s=d.sheets[0]!;s.name='Data';
 s.cells['1:1']={value:str('label')};s.cells['2:1']={value:fx('="text"')};s.cells['3:1']={value:num(42)};
 s.cells['1:2']={value:fx('=CELL("contents",A3)')};
 const calc=new WorkbookCalculator();let r=calc.calculate(d);
 for(const [source,expected]of [
  ['=CELL("address",AA25)',str('$AA$25')],['=CELL("row",A3:B8)',num(3)],['=CELL("col",AA25)',num(27)],
  ['=CELL("type",A1)',str('l')],['=CELL("type",A2)',str('v')],['=CELL("type",A3)',str('v')],
  ['=CELL("type",A4)',str('b')],['=CELL("contents",A2)',str('text')],['=CELL("contents",A4)',num(0)],
  ['=CELL("unknown",A1)',err('#VALUE!')]
 ] as const)assert.deepEqual(r.evaluate(s.id,source).value,expected,source);
 assert.equal(r.evaluate(s.id,'=CELL("filename",A1)').state,'unsupported');
 assert.equal(r.evaluate(s.id,'=CELL("address")').state,'unsupported');
 assert.deepEqual(r.get(s.id,1,2).value,num(42));
 const edited=structuredClone(d);edited.sheets[0]!.cells['3:1']={value:num(99)};r=calc.calculate(edited);
 assert.deepEqual(r.get(s.id,1,2).value,num(99));
});
const layout:PivotLayout={name:'SalesPivot',sourceSheetId:'sheet-1',source:{row:1,column:1,rowCount:6,columnCount:4},rowField:0,columnField:1,valueField:2,aggregate:'sum',caption:'Sum of Amount',totalCaption:'Grand Total',allCaption:'(All)',blankCaption:'(blank)',row:1,column:1};
const pivotCases:readonly [string,CellValue][]=[
 ['=GETPIVOTDATA("Amount",Report!A1)',num(150)],
 ['=GETPIVOTDATA("Sum of Amount",Report!D5,"Region","East")',num(80)],
 ['=GETPIVOTDATA("Amount",Report!A1,"Product","A")',num(70)],
 ['=GETPIVOTDATA("Amount",Report!A1,"Product","A","Region","East")',num(50)],
 ['=GETPIVOTDATA("Amount",Report!A1,"region","west","product","B")',num(50)],
 ['=GETPIVOTDATA("Amount",Report!A1,"Region","North")',err('#REF!')],
 ['=GETPIVOTDATA("Amount",Report!A1,"Year",2025)',err('#REF!')],
 ['=GETPIVOTDATA("Bad",Report!A1)',err('#REF!')],
 ['=GETPIVOTDATA("Amount",Report!Z99)',err('#REF!')],
];
function fixture(filter=false):DocumentSession{
 const d=createDocument('sheets','m52f-pivot');d.sheets[0]!.name='Data';
 const rows=[['Region','Product','Amount','Year'],['East','A',10,2025],['West','A',20,2025],['East','B',30,2025],['East','A',40,2026],['West','B',50,2026]];
 rows.forEach((r,i)=>r.forEach((v,j)=>d.sheets[0]!.cells[(i+1)+':'+(j+1)]={value:typeof v==='number'?num(v):str(v)}));
 d.sheets.push({id:'sheet-3',name:'Queries',cells:{},rows:{},columns:{},merges:[]});
 const session=new DocumentSession(d);session.execute(createPivotTable(session.snapshot(),'sheet-2',filter?{...layout,filterField:3,filterValue:num(2025)}:layout,'Report'));return session;
}
const doc=(s:DocumentSession)=>s.snapshot().document as SheetsDocument;
test('M52f GETPIVOTDATA visible grand, row/column and intersection totals plus selected report filter',()=>{
 const session=fixture(),d=doc(session),id='sheet-3',r=new WorkbookCalculator().calculate(d);
 for(const [source,expected]of pivotCases)assert.deepEqual(r.evaluate(id,source).value,expected,source);
 const filtered=doc(fixture(true)),f=new WorkbookCalculator().calculate(filtered);
 assert.deepEqual(f.evaluate(id,'=GETPIVOTDATA("Amount",Report!A1,"Year",2025)').value,num(60));
 assert.deepEqual(f.evaluate(id,'=GETPIVOTDATA("Amount",Report!A1,"Year",2026)').value,err('#REF!'));
 assert.deepEqual(f.evaluate(id,'=GETPIVOTDATA("Amount",Report!A3,"Region","East","Product","A")').value,num(10));
});
test('M52f pivot metadata worker transport, source refresh, dependencies, removal and undo',()=>{
 const session=fixture(),id='sheet-3';
 session.execute(preparePivotEdit(session.snapshot(),setCells(session.snapshot(),id,[{row:1,column:1,cell:{value:fx('=GETPIVOTDATA("Amount",Report!A1,"Region","East")')}},{row:1,column:2,cell:{value:fx('=A1*2')}}])));
 let before=doc(session),revision=session.revision;
 let worker=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,before,revision))),calc=new WorkbookCalculator(),r=calc.calculate(worker.document);
 assert.deepEqual(r.get(id,1,1).value,num(80));assert.deepEqual(r.get(id,1,2).value,num(160));
 assert.ok(worker.document.sheets.find(s=>s.id==='sheet-2')?.pivot);
 session.execute(preparePivotEdit(session.snapshot(),setCells(session.snapshot(),'sheet-1',[{row:4,column:3,cell:{value:num(130)}}])));
 let after=doc(session),update=createCalculationUpdate({revision,document:before},after,session.revision);
 worker=applyCalculationUpdate(worker,update);r=calc.calculate(worker.document);
 assert.deepEqual(r.get(id,1,1).value,num(180));assert.deepEqual(r.get(id,1,2).value,num(360));
 before=after;revision=session.revision;session.execute(removePivotTable(session.snapshot(),'sheet-2'));
 after=doc(session);update=createCalculationUpdate({revision,document:before},after,session.revision);assert.equal(update.kind,'full');
 worker=applyCalculationUpdate(worker,update);r=calc.calculate(worker.document);assert.deepEqual(r.get(id,1,1).value,err('#REF!'));
 session.undo();assert.deepEqual(calc.calculate(doc(session)).get(id,1,1).value,num(180));
});
test('M52f XLSX formulas/cache and pivot native graph roundtrip; 10 admitted BIFF8 text function IDs',()=>{
 const session=fixture(),id='sheet-3';
 session.execute(setCells(session.snapshot(),id,[{row:1,column:1,cell:{value:fx(pivotCases[0]![0])}},{row:2,column:1,cell:{value:fx('=CELL("address",A1)')}}]));
 const d=doc(session),bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId),cache=new Map(o.cachedValues);
 const queryId=o.document.sheets.find(s=>s.name==='Queries')!.id;
 assert.equal(o.native.pivotGraphs.size,1);assert.deepEqual(cache.get(queryId+'!1:1'),num(150));assert.deepEqual(cache.get(queryId+'!2:1'),str('$A$1'));
 assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 const old=createDocument('sheets','m52f-legacy'),s=old.sheets[0]!;
 const cases=[...widthCases.map(([f,v])=>[f,str(v)] as const),...byteCases].filter(([f])=>Object.hasOwn(BIFF8_FUNCTION_IDS,f.slice(1).split('(')[0]!));
 assert.equal(new Set(cases.map(([f])=>f.slice(1).split('(')[0])).size,10);
 for(const [i,[source]]of cases.entries())s.cells[(i+1)+':1']={value:fx(source)};
 const legacy=openLegacyXls(writeLegacyXls(old),old.documentId),values=new Map(legacy.cachedValues);
 for(const [i,[source,expected]]of cases.entries())assert.deepEqual(values.get(s.id+'!'+(i+1)+':1'),expected,source);
});
