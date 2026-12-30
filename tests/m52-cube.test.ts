// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,type CellValue} from '@office-ex/core';
import {WorkbookCalculator,availableFormulaFunctions,formulaFunctionInfo,formulaToXlsx,formulaFromXlsx,createWorkerCalculationUpdate,unpackWorkerCalculationUpdate,applyCalculationUpdate} from '@office-ex/sheets';
import {openSheetsXlsx,writeSheetsXlsx,saveSheetsXlsx,openOpc} from '@office-ex/ooxml';
import {writeLegacyXls} from '@office-ex/format-service';
const str=(value:string)=>({kind:'string' as const,value});
const num=(value:number)=>({kind:'number' as const,value});
const formula=(source:string)=>({kind:'formula' as const,source});
const error=(value:'#N/A'|'#VALUE!'|'#NAME?'|'#REF!')=>({kind:'error' as const,value});
const conn='"EXCUBE_Sales"';
const calls=['CUBEMEMBER','CUBEMEMBERPROPERTY','CUBESET','CUBESETCOUNT','CUBERANKEDMEMBER','CUBEVALUE','CUBEKPIMEMBER'];
function model(){
 const d=createDocument('sheets','cube-real-data'),s=d.sheets[0]!;
 s.name='Facts';
 const rows:(string|number)[][]=[['D:Region','D:Product','M:Sales','M:Target'],['East','A',10,12],['West','A',20,15],['East','B',30,25],['North','B',5,9],['West','B',8,10]];
 for(const [r,row]of rows.entries())for(const [c,v]of row.entries())s.cells[(r+1)+':'+(c+1)]={value:typeof v==='number'?num(v):str(v)};
 const props=[['Member','Property','Value'],['[Region].&[East]','Manager','Jo'],['[Region].&[West]','Manager','Lee']];
 for(const [r,row]of props.entries())for(const [c,v]of row.entries())s.cells[(r+1)+':'+(c+6)]={value:str(v)};
 const kpi:(string|number)[][]=[['Name','Property','Member'],['Revenue',1,'[Measures].[Sales]'],['Revenue',2,'[Measures].[Target]']];
 for(const [r,row]of kpi.entries())for(const [c,v]of row.entries())s.cells[(r+1)+':'+(c+10)]={value:typeof v==='number'?num(v):str(v)};
 d.definedNames=[
  {name:'EXCUBE_Sales',source:'=Facts!$A$1:$D$6'},
  {name:'EXCUBE_Sales_PROPERTIES',source:'=Facts!$F$1:$H$3'},
  {name:'EXCUBE_Sales_KPI',source:'=Facts!$J$1:$L$3'},
 ];
 d.sheets.push({id:'report',name:'Report',cells:{},rows:{},columns:{},merges:[]});
 const report=d.sheets[1]!;
 const formulas=[
  '=CUBEMEMBER('+conn+',"[Region].&[East]","Eastern sales")',
  '=CUBESET('+conn+'," [Region].Members ","Regions",2,"[Measures].[Sales]")',
  '=CUBESETCOUNT(B1)',
  '=CUBERANKEDMEMBER('+conn+',B1,2,"Second")',
  '=CUBEVALUE('+conn+',A1,"[Measures].[Sales]")',
  '=CUBEVALUE('+conn+',B1,"[Measures].[Sales]")',
  '=CUBEMEMBERPROPERTY('+conn+',A1,"Manager")',
  '=CUBEKPIMEMBER('+conn+',"Revenue",2,"Goal")',
  '=CUBEVALUE('+conn+',A1,H1)',
  '=CUBEVALUE('+conn+',D1,"[Measures].[Sales]")',
  '=CUBEMEMBERPROPERTY('+conn+',A1,"MEMBER_UNIQUE_NAME")',
  '=A1',
 ];
 for(const [i,f]of formulas.entries())report.cells['1:'+(i+1)]={value:formula(f)};
 return d;
}
test('seven real local CUBE functions: caption identity, set sorting, custom property, KPI, and dependent aggregation',()=>{
 const d=model(),c=new WorkbookCalculator(),r=c.calculate(d);
 const expected:CellValue[]=[str('Eastern sales'),str('Regions'),num(3),str('Second'),num(40),num(73),str('Jo'),str('Goal'),num(37),num(28),str('[Region].&[East]'),str('Eastern sales')];
 for(const [i,v]of expected.entries())assert.deepEqual(r.get('report',1,i+1).value,v,'column '+(i+1));
 assert.equal(r.get('report',1,1).cube?.kind,'member');assert.equal(r.get('report',1,2).cube?.kind,'set');
 assert.equal(r.get('report',1,12).cube,undefined);
 assert.deepEqual(r.evaluate('report','=CUBEVALUE('+conn+',CUBEMEMBER('+conn+',"([Region].&[East],[Product].&[B])","ignored"),"[Measures].[Sales]")').value,num(30));
 assert.deepEqual(r.evaluate('report','=CUBESETCOUNT(CUBESET('+conn+',"{}"))').value,num(0));
 assert.deepEqual(r.evaluate('report','=CUBEVALUE('+conn+',"{}","[Measures].[Sales]")').value,str(''));
 assert.deepEqual(r.evaluate('report','=CUBEVALUE('+conn+',"([Region].&[North],[Product].&[A])")').value,str(''));
 assert.deepEqual(r.evaluate('report','=CUBEVALUE('+conn+',"[Product].&[B]")').value,num(43));
 assert.deepEqual(r.evaluate('report','=CUBEVALUE('+conn+',"{[Region].&[West],[Region].&[West]}")').value,num(28));
 assert.deepEqual(r.evaluate('report','=CUBEMEMBERPROPERTY('+conn+',CUBEMEMBER('+conn+',"[Region].&[West]","different"),"MEMBER_NAME")').value,str('West'));
 assert.deepEqual(r.evaluate('report','=CUBERANKEDMEMBER('+conn+',CUBESET('+conn+',"[Region].Members","",3),1)').value,str('East'));
 assert.deepEqual(r.evaluate('report','=CUBERANKEDMEMBER('+conn+',CUBESET('+conn+',"[Region].Members","",5),2)').value,str('West'));
 assert.deepEqual(r.evaluate('report','=CUBERANKEDMEMBER('+conn+',CUBESET('+conn+',"[Region].Members","",6),1)').value,str('North'));
 for(const name of calls){assert.ok(availableFormulaFunctions().some(f=>f.name===name));const e=formulaFunctionInfo(name)!.example;assert.equal(formulaFromXlsx(formulaToXlsx(e)),e);}
 const next=structuredClone(d);next.sheets[0]!.cells['3:3']={value:num(70)};
 const n=c.calculate(next);
 assert.deepEqual(n.get('report',1,4).value,str('Second'));assert.deepEqual(n.get('report',1,10).value,num(40));
 assert.deepEqual(n.get('report',1,6).value,num(123));
 const prev=applyCalculationUpdate(undefined,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(undefined,d,1)));
 const worker=new WorkbookCalculator();assert.deepEqual(worker.calculate(prev.document).get('report',1,10).value,num(28));
 const updated=applyCalculationUpdate(prev,unpackWorkerCalculationUpdate(createWorkerCalculationUpdate(prev,next,2)));
 assert.deepEqual(worker.calculate(updated.document).get('report',1,10).value,num(40));
});
test('cube rejects unresolved native providers and ambiguous dimensions, never invents a value',()=>{
 const d=model(),r=new WorkbookCalculator().calculate(d);
 const check=(f:string,v:CellValue)=>assert.deepEqual(r.evaluate('report',f).value,v,f);
 check('=CUBEMEMBER('+conn+',"[Region].&[Missing]")',error('#N/A'));
 check('=CUBESET('+conn+',"{[Region].&[East],[Product].&[A]}")',error('#N/A'));
 check('=CUBEVALUE('+conn+',"[Region].&[East]","[Region].&[West]")',error('#N/A'));
 check('=CUBESET('+conn+',"[Region].Members","",2)',error('#VALUE!'));
 check('=CUBERANKEDMEMBER('+conn+',B1,0)',error('#N/A'));
 check('=CUBESETCOUNT("Regions")',error('#N/A'));
 check('=CUBEKPIMEMBER('+conn+',"Unknown",1)',error('#N/A'));
 check('=CUBEMEMBER("EXCUBE_Missing","[Region].&[East]")',error('#NAME?'));
 assert.equal(r.evaluate('report','=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Sales]")').state,'unsupported');
 assert.equal(r.evaluate('report','=CUBEVALUE("https://example.invalid/olap","[Measures].[Sales]")').state,'unsupported');
 const bad=structuredClone(d);bad.sheets[0]!.cells['2:3']={value:formula('=1+2')};
 const failed=new WorkbookCalculator().calculate(bad).get('report',1,5);assert.equal(failed.state,'stale');assert.equal(failed.value,undefined);
});
test('XLSX persists explicit local source ranges, formulas and caches; native external connections are not fabricated',()=>{
 const d=model(),bytes=writeSheetsXlsx(d),o=openSheetsXlsx(bytes,d.documentId);
 const report=o.document.sheets[1]!,cache=new Map(o.cachedValues);
 assert.equal(report.cells['1:1']!.value.kind,'formula');assert.deepEqual(cache.get(report.id+'!1:5'),num(40));
 assert.deepEqual(new WorkbookCalculator().calculate(o.document).get(report.id,1,9).value,num(37));
 assert.equal([...openOpc(bytes).parts.keys()].some(p=>p.includes('connections.xml')),false);
 assert.deepEqual(saveSheetsXlsx(bytes,o.document),bytes);
 const next=structuredClone(o.document);next.sheets[0]!.cells['2:3']={value:num(100)};
 const edited=saveSheetsXlsx(bytes,next),q=openSheetsXlsx(edited,d.documentId);
 assert.deepEqual(new Map(q.cachedValues).get(q.document.sheets[1]!.id+'!1:5'),num(130));
 assert.deepEqual(q.document.definedNames,o.document.definedNames);
 assert.throws(()=>writeLegacyXls(d),{code:'unsupported'});
});

