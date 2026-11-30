// SPDX-License-Identifier: MIT
/** Synthetic producer profile: no user content or private document bytes. */
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,buildWriterNumberingMarkers,writerEmbeddedWorkbookAnchors,writerBookmarkAnchors,type WriterDocument,type Paragraph,type Table} from '@office-ex/core';
import {openWriterDocx,saveWriterDocx,writeWriterDocx,writeSheetsXlsx,openOpc,writeZip} from '@office-ex/ooxml';
import {inspectForEditor,prepareWriterDocxSave,serializeDraft} from '@office-ex/format-service';
import {replaceParagraphRange,resizeTableColumn,setTableBorder,setWriterPageStory,mergeTableCells} from '@office-ex/writer';
import {layoutWriter,type FontMetrics} from '@office-ex/render';
import {graphemeBoundaries} from '@office-ex/contracts';
import {PNG,JPEG} from './writer-image-fixture.js';
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',P='http://schemas.openxmlformats.org/package/2006/relationships',V='urn:schemas-microsoft-com:vml',O='urn:schemas-microsoft-com:office:office';
const A='http://schemas.openxmlformats.org/drawingml/2006/main',WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',PIC='http://schemas.openxmlformats.org/drawingml/2006/picture';
const enc=new TextEncoder(),dec=new TextDecoder();
const stock='<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75.0" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas>'+['if lineDrawn pixelLineWidth 0','sum @0 1 0','sum 0 0 @1','prod @2 1 2','prod @3 21600 pixelWidth','prod @3 21600 pixelHeight','sum @0 0 1','prod @6 1 2','prod @7 21600 pixelWidth','sum @8 21600 0','prod @7 21600 pixelHeight','sum @10 21600 0'].map(f=>'<v:f eqn="'+f+'"/>').join('')+'</v:formulas><v:path gradientshapeok="t" o:connecttype="rect" o:extrusionok="f"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>';
const p=(s:string,props='')=>'<w:p>'+(props?'<w:pPr>'+props+'</w:pPr>':'')+'<w:r><w:t xml:space="preserve">'+s+'</w:t></w:r></w:p>';
const margins='<w:tcMar><w:top w:w="60" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="30" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar>';
const table='<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="240" w:type="dxa"/><w:tblBorders>'+['top','left','bottom','right','insideH','insideV'].map(e=>'<w:'+e+' w:val="single" w:color="778899"/>').join('')+'</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="2400"/></w:tblGrid>'+[1,2].map(i=>'<w:tr>'+[2000,2600].map((width,j)=>'<w:tc><w:tcPr><w:tcW w:w="'+width+'" w:type="dxa"/>'+margins+'</w:tcPr>'+p('Cell '+i+' '+j)+'</w:tc>').join('')+'</w:tr>').join('')+'</w:tbl>';
const embedded=(i:number,template='')=>'<w:p><w:pPr><w:ind w:left="7500"/></w:pPr><w:r><w:object>'+template+'<v:shape id="_x0000_i'+i+'" type="#_x0000_t75" o:ole="" style="width:100pt;height:40pt;mso-width-percent:0;mso-height-percent:0;mso-width-percent:0;mso-height-percent:0"><v:imagedata r:id="rImage'+i+'" o:title=""/></v:shape><o:OLEObject DrawAspect="Icon" ObjectID="_Obj'+i+'" ProgID="Excel.Sheet.12" ShapeID="_x0000_i'+i+'" Type="Embed" r:id="rBook'+i+'"/></w:object></w:r></w:p>';
const picture='<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="76200" cy="57150"/><wp:docPr id="0" name="Picture" descr=""/><a:graphic><a:graphicData uri="'+PIC+'"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture" descr=""/><pic:cNvPicPr><a:picLocks noChangeAspect="true"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill><a:blip r:embed="rPhoto"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="76200" cy="57150"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
const font:FontMetrics={environmentId:'producer-test',measure(text,request){const b=graphemeBoundaries(text),clusters=b.slice(0,-1).map((start,i)=>({start,end:b[i+1]!,left:i*6000,right:(i+1)*6000}));return {advance:clusters.length*6000,ascent:100000,descent:30000,actualFamily:request.family,clusters,clusterPrecision:'exact'};}};
function fixture(){
 const d=createDocument('writer','producer-m7'),pkg=openOpc(writeWriterDocx(d)),parts=new Map(pkg.parts),main=pkg.mainPart!;
 const rels:{id:string;kind:string;target:string;mime:string;bytes:Uint8Array}[]=[];
 const add=(id:string,kind:string,target:string,mime:string,bytes:string|Uint8Array)=>rels.push({id,kind,target,mime,bytes:typeof bytes==='string'?enc.encode(bytes):bytes});
 const list='<w:numbering xmlns:w="'+W+'"><w:abstractNum w:abstractNumId="1"><w:lvl><w:start w:val="2"/><w:numFmt w:val="decimal"/><w:suff w:val="tab"/><w:lvlText w:val="%1."/><w:rPr><w:color w:val="3370ff"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>';
 add('rNum','numbering','numbering.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',list);
 add('rStyles','styles','styles.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml','<w:styles xmlns:w="'+W+'"/>');
 add('rHead','header','header1.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml','<w:hdr xmlns:w="'+W+'"><w:p/></w:hdr>');
 add('rFoot','footer','footer1.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml','<w:ftr xmlns:w="'+W+'"><w:p/></w:ftr>');
 // Unique verified raster bytes (fixture PNG for picture and two different
 // independently representable resources for the embedded previews).
 add('rImage1','image','media/preview1.png','image/png',JPEG);
 add('rImage2','image','media/preview2.png','image/png',PNG);
 // Independent, valid synthetic JPEG generated with Pillow.
 const photo=Buffer.from('/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/2wBDAQkJCQwLDBgNDRgyIRwhMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjL/wAARCAAGAAgDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwDl6KKK+uPmj//Z','base64');
 add('rPhoto','image','media/photo.jpeg','image/jpeg',photo);
 for(let i=1;i<=2;i++){const book=createDocument('sheets','book-'+i);book.sheets[0]!.cells['1:1']={value:{kind:'number',value:i}};add('rBook'+i,'package','embeddings/book'+i+'.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',writeSheetsXlsx(book));}
 for(const r of rels)parts.set('word/'+r.target,r.bytes);
 parts.set('word/_rels/document.xml.rels',enc.encode('<Relationships xmlns="'+P+'">'+rels.map(r=>'<Relationship Id="'+r.id+'" Type="'+R+'/'+r.kind+'" Target="'+r.target+'"/>').join('')+'</Relationships>'));
 parts.set('[Content_Types].xml',enc.encode(dec.decode(parts.get('[Content_Types].xml')!).replace('</Types>',rels.map(r=>'<Override PartName="/word/'+r.target+'" ContentType="'+r.mime+'"/>').join('')+'</Types>')));
 const xml='<w:document xmlns:w="'+W+'" xmlns:r="'+R+'" xmlns:v="'+V+'" xmlns:o="'+O+'" xmlns:a="'+A+'" xmlns:wp="'+WP+'" xmlns:pic="'+PIC+'"><w:body><w:p><w:pPr><w:pStyle w:val="1"/><w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="0"/></w:pPr><w:bookmarkStart w:id="1" w:name="Synthetic"/><w:r><w:rPr><w:strike/><w:shd w:fill="EFF0F1"/></w:rPr><w:t>Title</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'+p('Second','<w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="0"/>')+embedded(1,stock)+embedded(2)+table+picture+'<w:sectPr><w:footerReference w:type="default" r:id="rFoot"/><w:headerReference w:type="default" r:id="rHead"/><w:pgSz w:w="11900" w:h="16800" w:orient="portrait"/></w:sectPr></w:body></w:document>';
 parts.set(main,enc.encode(xml));return {bytes:writeZip(parts),parts,main,xml};
}
test('M7 final integrated producer DOCX supports shared inert VML, implicit list/page geometry, direct tables and picture locks',async()=>{
 const {bytes}=fixture(),src=openWriterDocx(bytes,'producer','Synthetic');
 assert.equal((await inspectForEditor(bytes,'producer.docx','producer')).report.readOnly,false);
 assert.deepEqual(saveWriterDocx(src,src.document),bytes);const section=src.document.sections[0]!,t=section.blocks.find(b=>b.type==='table')!;
 if(t.type!=='table')throw Error();
 assert.equal(section.nativeImplicitMargins,true);assert.equal(Object.keys(src.document.pageStories??{}).length,2);
 assert.equal(writerEmbeddedWorkbookAnchors(src.document).length,2);assert.equal(writerBookmarkAnchors(src.document).length,2);
 assert.deepEqual([...buildWriterNumberingMarkers(src.document).values()].map(m=>m.text),['2.','3.']);
 assert.equal(t.nativeTable?.indent,240*635);assert.deepEqual(t.nativeTable?.preferredWidths,[2000*635,2600*635]);assert.equal(t.nativeTable?.cellMargins,true);assert.equal(t.nativeTable?.implicitBorderSize,true);
 const img=section.blocks.at(-1)!;if(img.type!=='paragraph')throw Error();assert.equal(img.runs[0]?.type==='image'&&img.runs[0].nativePictureAspectLock,true);
 const s=new DocumentSession(src.document,{saved:true}),first=section.blocks[0]!,cell=t.rows[0]!.cells[0]!.blocks[0]!;
 const layout=layoutWriter(s.snapshot(),font);assert.ok(layout.warnings.includes('writer.table-preferred-width-estimated'));assert.ok(layout.warnings.includes('writer.list-implicit-geometry-estimated'));assert.ok(layout.warnings.includes('writer.embedded-preview-scaled'));assert.ok(layout.pages.flatMap(p=>p.images).some(img=>img.width<100*12700));
 assert.equal(layout.pages.flatMap(p=>p.tableCells)[0]!.x,section.page.margins.left+240*635);
 s.execute(replaceParagraphRange(s.snapshot(),first.id,0,5,'Edited','edit-head'));s.execute(replaceParagraphRange(s.snapshot(),cell.id,0,0,'Changed ','edit-cell'));
 const out=prepareWriterDocxSave(serializeDraft(s.snapshot().document),'producer',bytes),after=openWriterDocx(out,'producer','Synthetic');
 for(const [name,data]of openOpc(bytes).parts)if(name!=='word/document.xml')assert.deepEqual(openOpc(out).parts.get(name),data,name);
 const back=after.document.sections[0]!.blocks.find(b=>b.type==='table')! as Table;assert.deepEqual(back.nativeTable,t.nativeTable);
 assert.equal(writerEmbeddedWorkbookAnchors(after.document).length,2);
 assert.throws(()=>mergeTableCells(s.snapshot(),t.id,0,0,1,2),/preferred-width/);
 s.execute(resizeTableColumn(s.snapshot(),t.id,0,1850*635));s.execute(setTableBorder(s.snapshot(),t.id,{width:12700,color:{kind:'rgba',red:50,green:60,blue:70,alpha:255}}));
 const normalized=openWriterDocx(saveWriterDocx(src,s.snapshot().document),'producer','Synthetic').document.sections[0]!.blocks.find(b=>b.type==='table')! as Table;
 assert.equal(normalized.nativeTable?.preferredWidths,undefined);assert.equal(normalized.nativeTable?.implicitBorderSize,undefined);assert.equal(normalized.border?.width,12700);
 s.execute(setWriterPageStory(s.snapshot(),section.id,'header',{text:'New header',distance:228600},'header-edit'));
 assert.equal((s.snapshot().document as WriterDocument).sections[0]!.nativeImplicitMargins,undefined);
});
test('M7 final producer profile rejects unsafe templates, floating geometry, mismatched widths and mixed margins',()=>{
 const {parts,main,xml}=fixture();
 for(const mutate of [
  (x:string)=>x.replace('sum @0 1 0','sum @0 2 0'),
  (x:string)=>x.replace('mso-width-percent:0','mso-width-percent:50'),
  (x:string)=>x.replace('type="#_x0000_t75"','type="#unknown"'),
  (x:string)=>x.replace('w:w="2000" w:type="dxa"','w:w="2001" w:type="dxa"'),
  (x:string)=>x.replace('w:top w:w="60"','w:top w:w="61"'),
 ]){
  const changed=mutate(xml);assert.notEqual(changed,xml);const copy=new Map(parts);copy.set(main,enc.encode(changed));assert.throws(()=>openWriterDocx(writeZip(copy),'bad','Bad'));
 }
});
