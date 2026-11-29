// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,writerEmbeddedWorkbookAnchors,patchCommand,type WriterDocument} from '@office-ex/core';
import {writeWriterDocx,openWriterDocx,saveWriterDocx,openOpc,writeZip,writeSheetsXlsx} from '@office-ex/ooxml';
import {replaceParagraphRange,paragraphText,copyWriterFragment,removeInlineImage,resizeInlineImage,splitParagraph,insertImageAfter} from '@office-ex/writer';
import {inspectForEditor,prepareWriterDocxSave,serializeDraft,parseDraft} from '@office-ex/format-service';
import {PNG,JPEG} from './writer-image-fixture.js';
const enc=new TextEncoder(),dec=new TextDecoder(),R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',PR='http://schemas.openxmlformats.org/package/2006/relationships';
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main',V='urn:schemas-microsoft-com:vml',O='urn:schemas-microsoft-com:office:office';
const obj='<w:object w:dxaOrig="2000" w:dyaOrig="400"><v:shape id="_x0000_i1025" o:ole="" style="width:100pt;height:20pt"><v:imagedata r:id="rPreview" o:title=""/></v:shape><o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" DrawAspect="Icon" ShapeID="_x0000_i1025" ObjectID="_12345" r:id="rEmbedded"/></w:object>';
function fixture(object=obj,image:Uint8Array=PNG,workbook?:Uint8Array,body?:string){
  const original=createDocument('writer','embed');const pkg=openOpc(writeWriterDocx(original)),parts=new Map(pkg.parts),main=pkg.mainPart!;
  let xml=dec.decode(parts.get(main)!);
  xml=xml.replace('<w:document xmlns:w="'+W+'"','<w:document xmlns:w="'+W+'" xmlns:v="'+V+'" xmlns:o="'+O+'" xmlns:r="'+R+'"');
  xml=xml.replace(/(<w:body>)[\s\S]*?(<w:sectPr>)/,'$1'+(body??'<w:p><w:r><w:t>Before</w:t></w:r><w:r>'+object+'</w:r><w:r><w:t>After</w:t></w:r></w:p><w:p><w:r><w:t>Other</w:t></w:r></w:p>')+'$2');
  parts.set(main,enc.encode(xml));parts.set('word/media/preview.png',image);
  const book=createDocument('sheets','book');book.sheets[0]!.cells['1:1']={value:{kind:'number',value:42}};
  parts.set('word/embeddings/book.xlsx',workbook??writeSheetsXlsx(book));
  parts.set('word/_rels/document.xml.rels',enc.encode('<Relationships xmlns="'+PR+'"><Relationship Id="rPreview" Type="'+R+'/image" Target="media/preview.png"/><Relationship Id="rEmbedded" Type="'+R+'/package" Target="embeddings/book.xlsx"/></Relationships>'));
  parts.set('[Content_Types].xml',enc.encode(dec.decode(parts.get('[Content_Types].xml')!).replace('</Types>','<Default Extension="png" ContentType="image/png"/><Override PartName="/word/embeddings/book.xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/></Types>')));
  return writeZip(parts);
}
function xmlOf(b:Uint8Array){const p=openOpc(b);return dec.decode(p.parts.get(p.mainPart!)!);}
function sameParts(a:Uint8Array,b:Uint8Array){const x=openOpc(a),y=openOpc(b);assert.deepEqual([...x.parts.keys()].sort(),[...y.parts.keys()].sort());for(const [name,data]of x.parts)if(name!==x.mainPart)assert.deepEqual(y.parts.get(name),data,name);}
function range(id:string,start:number,end:number){return {anchor:{paragraphId:id,offset:start},focus:{paragraphId:id,offset:end}};}
test('M7.7 D semantic embedded XLSX preserves original bytes, raster, relationships and editable surrounding text',async()=>{
  for(const img of [PNG,JPEG]){
    const original=fixture(obj,img),src=openWriterDocx(original,'embedded','Embedded');
    assert.equal((await inspectForEditor(original,'embedded.docx','embedded')).report.readOnly,false);
    const session=new DocumentSession(src.document,{saved:true}),p=src.document.sections[0]!.blocks[0]!;
    assert.equal(p.type,'paragraph');if(p.type!=='paragraph')throw Error();
    assert.equal(paragraphText(session.snapshot(),p.id),'Before\uFFFCAfter');
    const image=p.runs.find(r=>r.type==='image')!;assert.equal(image.type,'image');if(image.type!=='image')throw Error();
    assert.equal(image.nativeEmbeddedWorkbookId,'rEmbedded');assert.equal(image.width,1270000);assert.equal(image.height,254000);
    assert.equal(src.document.resources[image.resourceId]!.mimeType,img===PNG?'image/png':'image/jpeg');
    assert.equal(writerEmbeddedWorkbookAnchors(src.document).length,1);assert.deepEqual(saveWriterDocx(src,src.document),original);
    assert.throws(()=>removeInlineImage(session.snapshot(),image.id),/embedded workbook/i);
    assert.throws(()=>resizeInlineImage(session.snapshot(),image.id,500000),/embedded workbook/i);
    assert.throws(()=>copyWriterFragment(session.snapshot(),range(p.id,6,7)),/embedded workbook/i);
    assert.throws(()=>session.execute(replaceParagraphRange(session.snapshot(),p.id,6,7,'','erase')),/embedded workbook/i);
    assert.throws(()=>session.execute(splitParagraph(session.snapshot(),p.id,3,'split')),/embedded workbook/i);
    assert.throws(()=>writeWriterDocx(src.document),/embedded workbook/i);
    session.execute(replaceParagraphRange(session.snapshot(),p.id,0,6,'更新','edit'));
    const before=session.snapshot(),model=before.document as WriterDocument;
    assert.deepEqual(parseDraft(serializeDraft(model)),model);
    assert.equal(paragraphText(before,p.id),'更新\uFFFCAfter');
    assert.equal(Object.keys(model.resources).length,1);
    const edited=prepareWriterDocxSave(serializeDraft(model),'embedded',original);
    sameParts(original,edited);assert.match(xmlOf(edited),/OLEObject/);assert.match(xmlOf(edited),/rEmbedded/);assert.match(xmlOf(edited),/更新/);
    const reopen=openWriterDocx(edited,'embedded','Embedded');
    assert.deepEqual(writerEmbeddedWorkbookAnchors(reopen.document).map(({id,paragraphId,...v})=>v),writerEmbeddedWorkbookAnchors(model).map(({id,paragraphId,...v})=>v));
    const again=new DocumentSession(reopen.document);again.execute(replaceParagraphRange(again.snapshot(),reopen.document.sections[0]!.blocks[1]!.id,0,5,'Again','second'));
    const second=prepareWriterDocxSave(serializeDraft(again.snapshot().document),'embedded',edited);sameParts(original,second);assert.match(xmlOf(second),/Again/);
    const stripped=structuredClone(model);const b=stripped.sections[0]!.blocks[0]!;if(b.type!=='paragraph')throw Error();b.runs=b.runs.filter(r=>r.type!=='image');
    assert.throws(()=>saveWriterDocx(src,stripped),/embedded workbook/i);
    session.undo();assert.deepEqual(saveWriterDocx(src,session.snapshot().document),original);session.redo();assert.equal(paragraphText(session.snapshot(),p.id),'更新\uFFFCAfter');
  }
});
test('M7.7 D fail closed on missing, reused, active or floating embedded objects',()=>{
  const bad=[
    obj.replace('Type="Embed"','Type="Link"'),
    obj.replace('Excel.Sheet.12','Package'),
    obj.replace('r:id="rPreview"','r:id="missing"'),
    obj.replace('width:100pt;height:20pt','position:absolute;width:100pt;height:20pt'),
    obj.replace('o:title=""','src="https://example.invalid/remote.png"'),
    obj.replace('ShapeID="_x0000_i1025"','ShapeID="different"'),
    obj.replace('<v:imagedata','<v:imagedata onload="alert(1)"'),
    obj.replace('r:id="rEmbedded"','r:id="missing"'),
  ];
  for(const badObject of bad)assert.throws(()=>openWriterDocx(fixture(badObject),'bad','Bad'));
  assert.throws(()=>openWriterDocx(fixture(obj,PNG,undefined,'<w:p><w:r><w:t>Orphan</w:t></w:r></w:p>'),'bad','Bad'),/unrepresented embedded workbook/i);
  assert.throws(()=>openWriterDocx(fixture(obj,PNG,undefined,'<w:p><w:r>'+obj+'</w:r><w:r>'+obj+'</w:r></w:p>'),'bad','Bad'),/reused workbook/i);
  const nested=openOpc(writeSheetsXlsx(createDocument('sheets','unsafe'))),parts=new Map(nested.parts);
  parts.set('xl/_rels/workbook.xml.rels',enc.encode(dec.decode(parts.get('xl/_rels/workbook.xml.rels')!).replace('</Relationships>','<Relationship Id="bad" Type="'+R+'/externalLinkPath" TargetMode="External" Target="https://example.invalid/external.xlsx"/></Relationships>')));
  assert.throws(()=>openWriterDocx(fixture(obj,PNG,writeZip(parts)),'bad','Bad'),/passive unlinked unsigned XLSX/i);
});
