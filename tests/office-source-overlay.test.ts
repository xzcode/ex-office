// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,makeImageResource,DEFAULT_SLIDE_TABLE_STYLE,type SheetsDocument,type WriterDocument,type SlidesDocument} from '@office-ex/core';
import {openOpc,writeZip,writeSheetsXlsx,writeWriterDocx,writeSlidesPptx,recoverEditableOffice,supportsSourceOverlay,saveSourceOverlay,parseXml,serializeXml,childElements} from '@office-ex/ooxml';
import {inspectForEditor,prepareCompatibleOfficeSave} from '@office-ex/format-service';
import {replaceParagraphRange} from '@office-ex/writer';
import {formatCells} from '@office-ex/sheets';
import {replaceShapeText} from '@office-ex/slides';

import {PNG} from './writer-image-fixture.js';
const S='http://schemas.openxmlformats.org/spreadsheetml/2006/main',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',X='http://schemas.microsoft.com/office/spreadsheetml/';
const enc=new TextEncoder(),dec=new TextDecoder();
function patch(bytes:Uint8Array,path:string,fn:(s:string)=>string){const pkg=openOpc(bytes),parts=new Map(pkg.parts),old=dec.decode(parts.get(path)!),next=fn(old);assert.notEqual(next,old);parts.set(path,enc.encode(next));return writeZip(parts);}
function assertParts(before:Uint8Array,after:Uint8Array,exceptions:string[]){const a=openOpc(before),b=openOpc(after);assert.equal(a.parts.size,b.parts.size);for(const [k,v]of a.parts)if(!exceptions.includes(k))assert.deepEqual(b.parts.get(k),v,k);}
function gridFixture(){
 const d=createDocument('sheets','overlay-grid','Synthetic');const s=d.sheets[0]!;
 for(const k of ['1:1','1:2','2:1'])s.cells[k]={value:{kind:'string',value:'Shared text'},style:{verticalAlignment:'center'}};
 s.cells['2:2']={value:{kind:'number',value:12},style:{verticalAlignment:'center'},numberFormat:'#,##0'};
 const pkg=openOpc(writeSheetsXlsx(d)),parts=new Map(pkg.parts);
 const wb=dec.decode(parts.get('xl/workbook.xml')!).replace('<workbook ','<workbook xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x15="'+X+'2010/11/main" xmlns:x15ac="'+X+'2010/11/ac" xmlns:xr="'+X+'2014/revision" xmlns:xcalcf="'+X+'2018/calcfeatures" mc:Ignorable="x15 xr xcalcf" ').replace('<sheets>','<mc:AlternateContent><mc:Choice Requires="x15"><x15ac:absPath url="/synthetic/"/></mc:Choice></mc:AlternateContent><xr:revisionPtr revIDLastSave="0" documentId="Synthetic"/><sheets>').replace('</workbook>','<extLst><ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}"><x15:workbookPr chartTrackingRefBase="1"/></ext><ext uri="{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"><xcalcf:calcFeatures><xcalcf:feature name="microsoft.com:LET_WF"/></xcalcf:calcFeatures></ext></extLst></workbook>');
 parts.set('xl/workbook.xml',enc.encode(wb));
 const ws=dec.decode(parts.get('xl/worksheets/sheet1.xml')!).replace(/t="inlineStr"([^>]*)><is><t xml:space="preserve">Shared text<\/t><\/is>/g,'t="s"$1><v>0</v>').replace('</worksheet>','<phoneticPr fontId="0" type="noConversion"/></worksheet>');
 assert.equal((ws.match(/t="s"/g)??[]).length,3);parts.set('xl/worksheets/sheet1.xml',enc.encode(ws));
 parts.set('xl/sharedStrings.xml',enc.encode('<sst xmlns="'+S+'" count="3" uniqueCount="1"><si><t>Shared text</t><phoneticPr fontId="0" type="noConversion"/></si></sst>'));
 parts.set('[Content_Types].xml',enc.encode(dec.decode(parts.get('[Content_Types].xml')!).replace('</Types>','<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')));
 parts.set('xl/_rels/workbook.xml.rels',enc.encode(dec.decode(parts.get('xl/_rels/workbook.xml.rels')!).replace('</Relationships>','<Relationship Id="rIdTestShared" Type="'+R+'/sharedStrings" Target="sharedStrings.xml"/></Relationships>')));
 return writeZip(parts);
}
test('M8 source overlay: workbook producer metadata, repeated shared values, scalar changes and new cells retain original styles and graph',async()=>{
 const bytes=gridFixture(),inspection=await inspectForEditor(bytes,'synthetic.xlsx','overlay-grid');assert.equal(inspection.sourceOverlay,true);assert.ok(inspection.editableCopy);
 const model=structuredClone(inspection.editableCopy.document) as SheetsDocument;
 assert.deepEqual(saveSourceOverlay(bytes,model.documentId,model),bytes);
 model.sheets[0]!.cells['1:1']!.value={kind:'string',value:'Independent update'};
 model.sheets[0]!.cells['2:2']!.value={kind:'number',value:45};
 model.sheets[0]!.cells['3:3']={value:{kind:'boolean',value:true}};
 const envelope=enc.encode(JSON.stringify({mode:'source-overlay',documentId:model.documentId,document:model})),out=prepareCompatibleOfficeSave('xlsx',envelope,model.documentId,bytes);
 const next=recoverEditableOffice(out,model.documentId,model.title).document as SheetsDocument;
 assert.deepEqual(next,model);assert.equal(next.sheets[0]!.cells['1:2']!.value.kind,'string');assert.deepEqual(next.sheets[0]!.cells['1:2']!.value,{kind:'string',value:'Shared text'});
 assertParts(bytes,out,['xl/worksheets/sheet1.xml','xl/sharedStrings.xml']);
 const x=openOpc(out),shared=dec.decode(x.parts.get('xl/sharedStrings.xml')!);assert.match(shared,/count="2"/);assert.match(shared,/Shared text/);
 const ws=dec.decode(x.parts.get('xl/worksheets/sheet1.xml')!);assert.match(ws,/Independent update/);assert.match(ws,/phoneticPr/);
 const changed=structuredClone(next);changed.sheets[0]!.cells['1:1']!.style!.bold=true;
 const styled=saveSourceOverlay(bytes,model.documentId,changed);assert.equal((recoverEditableOffice(styled,model.documentId,model.title).document as SheetsDocument).sheets[0]!.cells['1:1']!.style?.bold,true);
 assertParts(bytes,styled,['xl/worksheets/sheet1.xml','xl/sharedStrings.xml','xl/styles.xml']);
 const second=structuredClone(model);second.sheets[0]!.cells['1:2']!.value={kind:'boolean',value:false};const again=saveSourceOverlay(bytes,model.documentId,second);assert.deepEqual(recoverEditableOffice(again,model.documentId,model.title).document,second);
 const dependent=patch(bytes,'xl/worksheets/sheet1.xml',s=>s.replace('<v>12</v>','<f t="array" ref="B2">6*2</f><v>12</v>'));
 assert.equal(supportsSourceOverlay(dependent,model),false);
 assert.throws(()=>saveSourceOverlay(dependent,model.documentId,model),/dependent|formula/i);
 const unknown=patch(bytes,'xl/workbook.xml',s=>s.replace('</xcalcf:calcFeatures>','<xcalcf:unexpected/></xcalcf:calcFeatures>'));
 assert.equal(supportsSourceOverlay(unknown,model),false);
});
test('M8 source overlay: Word original paragraph text, direct style and unknown source decoration remain intact',async()=>{
 const d=createDocument('writer','overlay-word','Synthetic');d.sections[0]!.blocks=[{id:'p',type:'paragraph',runs:[{id:'r',type:'text',text:'Before',style:{bold:true}}]},{id:'p2',type:'paragraph',runs:[{id:'r2',type:'text',text:'Other'}]}];
 const bytes=patch(writeWriterDocx(d),'word/document.xml',s=>s.replace('Before</w:t>','Before</w:t>').replace('<w:rPr>','<w:rPr><w:smallCaps/>'));
 const v=await inspectForEditor(bytes,'word.docx',d.documentId);assert.equal(v.sourceOverlay,true,v.semanticFailure?.detail);const base=v.editableCopy!.document as WriterDocument;
 const s=new DocumentSession(base,{saved:true}),p=base.sections[0]!.blocks[0]!;
 s.execute(replaceParagraphRange(s.snapshot(),p.id,0,6,'After','overlay'));
 const model=s.snapshot().document,out=saveSourceOverlay(bytes,d.documentId,model);
 assertParts(bytes,out,['word/document.xml']);
 assert.match(dec.decode(openOpc(out).parts.get('word/document.xml')!),/smallCaps/);assert.match(dec.decode(openOpc(out).parts.get('word/document.xml')!),/After/);
});
test('M8 source overlay: PPTX direct text editing retains source extension and raster; unsupported geometry changes require copy',async()=>{
 const d=createDocument('slides','overlay-ppt','Synthetic'),img=makeImageResource(PNG);d.resources[img.id]=img;
 const g={x:100000,y:100000,width:3000000,height:1000000,rotation:0};
 d.slides[0]!.shapes=[{id:'text',type:'text',geometry:g,runs:[{id:'r',type:'text',text:'Before',style:{bold:true}}]},{id:'pic',type:'image',geometry:{...g,y:1500000},resourceId:img.id}];
 const bytes=patch(writeSlidesPptx(d),'ppt/slides/slide1.xml',s=>s.replace('</p:sld>','<p:extLst><p:ext uri="{11111111-1111-1111-1111-111111111111}"/></p:extLst></p:sld>'));
 const v=await inspectForEditor(bytes,'deck.pptx',d.documentId);assert.equal(v.sourceOverlay,true,v.semanticFailure?.detail);const model=structuredClone(v.editableCopy!.document) as SlidesDocument;
 const shape=model.slides[0]!.shapes[0]!;if(shape.type!=='text')throw Error();shape.runs[0]!.text='After';
 const out=saveSourceOverlay(bytes,d.documentId,model);assertParts(bytes,out,['ppt/slides/slide1.xml']);assert.match(dec.decode(openOpc(out).parts.get('ppt/slides/slide1.xml')!),/extLst/);
 const changed=structuredClone(model);changed.slides[0]!.shapes[0]!.geometry.x+=100;assert.throws(()=>saveSourceOverlay(bytes,d.documentId,changed),/geometry changed/);
});

test('M8 format overlay: copy-on-write fonts, alignment, fill, borders and number formats preserve pre-existing style records',async()=>{
 const bytes=patch(gridFixture(),'xl/styles.xml',x=>x.replace('</font>','<strike/></font>').replace('vertical="center"','vertical="center" textRotation="15"'));
 const base=recoverEditableOffice(bytes,'overlay-format','Synthetic').document as SheetsDocument;
 const session=new DocumentSession(base,{saved:true}),sheet=base.sheets[0]!;
 const rgb={kind:'rgba' as const,red:22,green:88,blue:144,alpha:255};
 session.execute(formatCells(session.snapshot(),sheet.id,{row:1,column:1,rowCount:1,columnCount:1},{style:{bold:true,italic:true,fontFamily:'Calibri',fontSize:177800,color:rgb,fill:rgb,alignment:'end',wrapText:true,diagonalBorder:{line:'mediumDashDot',color:rgb,up:true}},numberFormat:'0.0000'}));
 const model=session.snapshot().document,out=saveSourceOverlay(bytes,base.documentId,model),a=openOpc(bytes),b=openOpc(out);
 assertParts(bytes,out,['xl/styles.xml','xl/worksheets/sheet1.xml']);
 const before=parseXml(a.parts.get('xl/styles.xml')!).documentElement!,after=parseXml(b.parts.get('xl/styles.xml')!).documentElement!;
 const nodes=(e:typeof before,k:string)=>childElements(childElements(e).find(c=>c.localName===k)!);
 const signature=(e:typeof before):unknown=>[e.localName,Array.from({length:e.attributes.length},(_,i)=>{const a=e.attributes.item(i)!;return [a.name,a.value];}).filter(x=>!x[0]!.startsWith('xmlns')).sort(),childElements(e).map(signature)];
 for(const k of ['fonts','fills','borders','cellXfs','cellStyleXfs','cellStyles']){
  const orig=nodes(before,k),now=nodes(after,k);assert.deepEqual(now.slice(0,orig.length).map(signature),orig.map(signature),k);
 }
 const ws=parseXml(b.parts.get('xl/worksheets/sheet1.xml')!).documentElement!,data=childElements(ws).find(x=>x.localName==='sheetData')!,cells=childElements(childElements(data)[0]!);
 const xf=nodes(after,'cellXfs')[Number(cells[0]!.getAttribute('s'))]!,font=nodes(after,'fonts')[Number(xf.getAttribute('fontId'))]!;
 assert.ok(childElements(font).some(n=>n.localName==='strike'));assert.equal(childElements(xf).find(n=>n.localName==='alignment')!.getAttribute('textRotation'),'15');
 const reopened=recoverEditableOffice(out,base.documentId,base.title).document as SheetsDocument;
 assert.deepEqual(reopened.sheets[0]!.cells['1:2'],base.sheets[0]!.cells['1:2']);
 assert.equal(reopened.sheets[0]!.cells['1:1']!.style?.bold,true);assert.equal(reopened.sheets[0]!.cells['1:1']!.numberFormat,'0.0000');assert.deepEqual(reopened.sheets[0]!.cells['1:1']!.style?.diagonalBorder,{line:'mediumDashDot',color:rgb,up:true});
 session.undo();assert.deepEqual(saveSourceOverlay(bytes,base.documentId,session.snapshot().document),bytes);
 const second=structuredClone(reopened);second.sheets[0]!.cells['1:1']!.style!.bold=false;delete second.sheets[0]!.cells['1:1']!.style!.diagonalBorder;second.sheets[0]!.cells['1:1']!.numberFormat='General';
 const again=saveSourceOverlay(out,base.documentId,second),r=recoverEditableOffice(again,base.documentId,base.title).document as SheetsDocument;
 assert.equal(!!r.sheets[0]!.cells['1:1']!.style?.bold,false);assert.equal(r.sheets[0]!.cells['1:1']!.style?.diagonalBorder,undefined);
});
test('M8 text overlay: independent existing PPT paragraphs and table cells preserve original text run markup',async()=>{
 const d=createDocument('slides','overlay-multiparagraph','Synthetic'),g={x:100000,y:100000,width:3000000,height:1000000,rotation:0};
 d.slides[0]!.shapes=[{id:'text',type:'text',geometry:g,runs:[{id:'r1',type:'text',text:'Alpha ',style:{bold:true}},{id:'r2',type:'text',text:'Beta',style:{italic:true}},{id:'r3',type:'text',text:'\n'},{id:'r4',type:'text',text:'Second'}]},
 {id:'table',type:'table',geometry:{...g,y:1800000,width:2000000},table:{styleId:DEFAULT_SLIDE_TABLE_STYLE,columnWidths:[1000000,1000000],rowHeights:[1000000],cells:[['One\nTwo','Other']]}}];
 const bytes=patch(writeSlidesPptx(d),'ppt/slides/slide1.xml',s=>s.replace('</p:sld>','<p:extLst><p:ext uri="{123}"/></p:extLst></p:sld>'));
 const v=await inspectForEditor(bytes,'deck.pptx',d.documentId);assert.equal(v.sourceOverlay,true);
 const model=structuredClone(v.editableCopy!.document) as SlidesDocument,shape=model.slides[0]!.shapes[0]!,table=model.slides[0]!.shapes[1]!;
 if(shape.type!=='text'||table.type!=='table')throw Error();
 shape.runs.find(r=>r.text==='Beta')!.text='Changed';shape.runs.find(r=>r.text==='Second')!.text='New second';table.table.cells[0]![0]='One\nNew two';
 const output=saveSourceOverlay(bytes,d.documentId,model);assertParts(bytes,output,['ppt/slides/slide1.xml']);
 const xml=dec.decode(openOpc(output).parts.get('ppt/slides/slide1.xml')!);assert.match(xml,/New second/);assert.match(xml,/New two/);assert.match(xml,/Alpha /);assert.match(xml,/extLst/);
 const after=recoverEditableOffice(output,d.documentId,d.title).document as SlidesDocument,changed=after.slides[0]!.shapes[0]!,t=after.slides[0]!.shapes[1]!;
 if(changed.type!=='text'||t.type!=='table')throw Error();assert.equal(changed.runs.map(r=>r.text).join(''),'Alpha Changed\nNew second');assert.deepEqual(t.table.cells,[['One\nNew two','Other']]);assert.equal(changed.runs.find(r=>r.text==='Changed')!.style?.italic,true);
 const unsafe=structuredClone(model),s=unsafe.slides[0]!.shapes[0]!;if(s.type!=='text')throw Error();s.runs[0]!.text+='\nExtra';assert.throws(()=>saveSourceOverlay(bytes,d.documentId,unsafe),/paragraph count/i);
});

test('M8 ordinary formula overlays recalculate across sheets, preserve source styles, and reject ambiguous cached/dependency semantics',async()=>{
 const bytes=patch(gridFixture(),'xl/worksheets/sheet1.xml',s=>s.replace('<v>12</v>','<f>6*2</f><v>12</v>'));
 const v=await inspectForEditor(bytes,'formula.xlsx','overlay-formulas');assert.equal(v.sourceOverlay,true);const base=v.editableCopy!.document as SheetsDocument;
 assert.deepEqual(saveSourceOverlay(bytes,base.documentId,base),bytes);
 const m=structuredClone(base);m.sheets[0]!.cells['2:2']!.value={kind:'number',value:21};
 m.sheets[0]!.cells['3:1']={value:{kind:'formula',source:'=B2*2'}};
 m.sheets[0]!.cells['4:1']={value:{kind:'formula',source:'=IF(A3=42,"OK","BAD")'}};
 const out=saveSourceOverlay(bytes,m.documentId,m);assertParts(bytes,out,['xl/worksheets/sheet1.xml']);
 const xml=dec.decode(openOpc(out).parts.get('xl/worksheets/sheet1.xml')!);assert.match(xml,/<f>B2\*2<\/f><v>42<\/v>/);assert.match(xml,/<v>OK<\/v>/);
 const after=recoverEditableOffice(out,m.documentId,m.title).document as SheetsDocument;
 assert.deepEqual(after,m);
 const second=structuredClone(after);second.sheets[0]!.cells['2:2']!.value={kind:'number',value:7};
 const again=saveSourceOverlay(out,m.documentId,second),againXml=dec.decode(openOpc(again).parts.get('xl/worksheets/sheet1.xml')!);
 assert.match(againXml,/<f>B2\*2<\/f><v>14<\/v>/);assert.match(againXml,/<v>BAD<\/v>/);
 const stale=patch(bytes,'xl/worksheets/sheet1.xml',s=>s.replace('<f>6*2</f><v>12</v>','<f>6*2</f><v>99</v>'));
 assert.throws(()=>saveSourceOverlay(stale,m.documentId,m),/cache differs/i);
 const cycle=structuredClone(m);cycle.sheets[0]!.cells['3:1']!.value={kind:'formula',source:'=A3+1'};assert.throws(()=>saveSourceOverlay(bytes,m.documentId,cycle),/not safely calculable/i);
 const unsupported=patch(bytes,'xl/worksheets/sheet1.xml',s=>s.replace('<f>6*2</f>','<f>UNSUPPORTED(1)</f>'));
 assert.equal((await inspectForEditor(unsupported,'unknown.xlsx','overlay-formulas')).sourceOverlay,undefined);
});
test('M8 cross-run replacements preserve unaffected source formatting and native run elements in Word and PPT',()=>{
 const w=createDocument('writer','overlay-cross-word','Synthetic');
 w.sections[0]!.blocks=[{id:'p',type:'paragraph',runs:[{id:'r1',type:'text',text:'Hello ',style:{bold:true}},{id:'r2',type:'text',text:'beautiful',style:{italic:true}},{id:'r3',type:'text',text:' world',style:{underline:true}}]},{id:'p2',type:'paragraph',runs:[{id:'r4',type:'text',text:'Keep'}]}];
 const wb=patch(writeWriterDocx(w),'word/document.xml',s=>s.replace('<w:rPr>','<w:rPr><w:smallCaps/>'));
 const wm=recoverEditableOffice(wb,w.documentId,w.title).document as WriterDocument,ws=new DocumentSession(wm,{saved:true}),p=wm.sections[0]!.blocks[0]!;
 ws.execute(replaceParagraphRange(ws.snapshot(),p.id,3,12,'X','cross-edit'));
 const wo=saveSourceOverlay(wb,w.documentId,ws.snapshot().document);assertParts(wb,wo,['word/document.xml']);
 const wx=dec.decode(openOpc(wo).parts.get('word/document.xml')!);assert.match(wx,/HelX/);assert.match(wx,/ful/);assert.match(wx,/smallCaps/);
 const d=createDocument('slides','overlay-cross-slide','Synthetic'),g={x:100000,y:100000,width:4000000,height:1000000,rotation:0};
 d.slides[0]!.shapes=[{id:'t',type:'text',geometry:g,runs:[{id:'r1',type:'text',text:'Hello ',style:{bold:true}},{id:'r2',type:'text',text:'beautiful',style:{italic:true}},{id:'r3',type:'text',text:' world',style:{underline:true}}]}];
 const pb=patch(writeSlidesPptx(d),'ppt/slides/slide1.xml',s=>s.replace('</p:sld>','<p:extLst><p:ext uri="{123}"/></p:extLst></p:sld>')),pm=recoverEditableOffice(pb,d.documentId,d.title).document as SlidesDocument,ps=new DocumentSession(pm,{saved:true});
 let serial=0;ps.execute(replaceShapeText(ps.snapshot(),pm.slides[0]!.id,pm.slides[0]!.shapes[0]!.id,3,12,'X',()=> 'cross-'+(++serial)));
 const po=saveSourceOverlay(pb,d.documentId,ps.snapshot().document);assertParts(pb,po,['ppt/slides/slide1.xml']);const xml=dec.decode(openOpc(po).parts.get('ppt/slides/slide1.xml')!);assert.match(xml,/HelX/);assert.match(xml,/ful/);assert.match(xml,/extLst/);
});
