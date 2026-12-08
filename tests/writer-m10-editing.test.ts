// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {createDocument,DocumentSession,projectParagraph,type WriterDocument} from '@office-ex/core';
import {changeWriterCase,clearWriterCharacterFormatting,setWriterParagraphFormatting,writerStatistics,formatWriterRange,type WriterRange} from '@office-ex/writer';
import {writeWriterDocx,openWriterDocx,saveWriterDocx} from '@office-ex/ooxml';
import {writeLegacyDoc,openLegacyDoc} from '@office-ex/format-service';
import {layoutWriter,type FontMetrics} from '@office-ex/render';
import {graphemeBoundaries} from '@office-ex/contracts';
const para=(s:DocumentSession,i=0)=>{const d=s.snapshot().document;assert.equal(d.kind,'writer');const p=d.sections[0]!.blocks[i]!;assert.equal(p.type,'paragraph');return p;};
function sample(){
 const doc=createDocument('writer','m10-editing');
 doc.sections[0]!.blocks=[{id:'p1',type:'paragraph',style:{alignment:'center',lineHeight:254000},runs:[{type:'text',id:'r1',text:'a stra',style:{bold:true,language:'de-DE'}},{type:'text',id:'r2',text:'ße KEEP',style:{italic:true}},{type:'text',id:'empty',text:'',style:{underline:true}}]},
 {id:'p2',type:'paragraph',runs:[{type:'text',id:'r3',text:'HELLO world',style:{underline:true}}]}];
 return new DocumentSession(doc,{saved:true});
}
const range=(a:string,start:number,b:string,end:number):WriterRange=>({anchor:{paragraphId:a,offset:start},focus:{paragraphId:b,offset:end}});
test('M10 case transforms across styled runs, expands Unicode and keeps reverse selection and empty run',()=>{
 const s=sample(),before=s.snapshot(),plan=changeWriterCase(before,range('p1',8,'p1',2),'upper','m10-case');
 s.execute(plan.command);
 assert.equal(projectParagraph(para(s)),'a STRASSE KEEP');
 assert.deepEqual(plan.range,range('p1',9,'p1',2));
 assert.ok(para(s).runs.some(r=>r.type==='text'&&r.text==='STRA'&&r.style?.bold));
 assert.ok(para(s).runs.some(r=>r.type==='text'&&r.text==='SSE'&&r.style?.italic));
 assert.equal(para(s).runs.at(-1)!.id,'empty');
 assert.equal(s.historyUsage.items,1);s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M10 title, sentence, toggle, contextual lowercase and grapheme guards',()=>{
 for(const [mode,input,output]of [['title','hELLO wORLD','Hello World'],['sentence','hELLO. wORLD!','Hello. World!'],['toggle','Ab','aB'],['lower','ΟΣ','ος']] as const){
  const d=createDocument('writer','case-'+mode),p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');p.runs=[{type:'text',id:'r',text:input}];
  const s=new DocumentSession(d);s.execute(changeWriterCase(s.snapshot(),range(p.id,0,p.id,input.length),mode,'op').command);assert.equal(projectParagraph(para(s)),output);
 }
 const d=createDocument('writer','combining'),p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');
 p.runs=[{id:'r',type:'text',text:'e\u0301🙂'}];const s=new DocumentSession(d);
 assert.throws(()=>changeWriterCase(s.snapshot(),range(p.id,0,p.id,1),'upper','bad'));
});
test('M10 clear character formatting affects selected runs only and preserves language and paragraph properties',()=>{
 const s=sample(),before=s.snapshot();
 s.execute(clearWriterCharacterFormatting(before,range('p1',2,'p1',8),'m10-clear'));
 assert.equal(projectParagraph(para(s)),projectParagraph(before.document.kind==='writer'&&before.document.sections[0]!.blocks[0]!.type==='paragraph'?before.document.sections[0]!.blocks[0]!:para(s)));
 assert.equal(para(s).style?.alignment,'center');
 const cleared=para(s).runs.find(r=>r.type==='text'&&r.text==='stra');assert.ok(cleared?.type==='text');assert.equal(cleared.style?.bold,undefined);assert.equal(cleared.style?.language,'de-DE');
 assert.ok(para(s).runs.some(r=>r.type==='text'&&r.text==='a '&&r.style?.bold));
 assert.ok(para(s).runs.some(r=>r.type==='text'&&r.text===' KEEP'&&r.style?.italic));
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
});
test('M10 alignment and line-spacing presets apply to selected paragraphs in a single undo unit and survive DOC/DOCX',()=>{
 const s=sample(),before=s.snapshot();
 s.execute(setWriterParagraphFormatting(before,range('p1',1,'p2',5),{alignment:'justify',lineMultiple:360}));
 for(let i=0;i<2;i++){assert.equal(para(s,i).style?.lineMultiple,360);assert.equal(para(s,i).style?.alignment,'justify');assert.equal(para(s,i).style?.lineHeight,undefined);}
 assert.equal(s.historyUsage.items,1);
 const d=s.snapshot().document as WriterDocument;
 for(const read of [openWriterDocx(writeWriterDocx(d),d.documentId,d.title),openLegacyDoc(writeLegacyDoc(d),d.documentId,d.title)]){
  for(const p of read.document.sections[0]!.blocks){assert.equal(p.type,'paragraph');assert.equal(p.style?.lineMultiple,360);assert.equal(p.style?.alignment,'justify');}
 }
 s.undo();assert.deepEqual(s.snapshot().document,before.document);
 s.execute(setWriterParagraphFormatting(s.snapshot(),range('p1',0,'p2',0),{alignment:'end'}));assert.equal(para(s,1).style?.alignment,undefined);
});
test('M10 native DOCX strike and text shading edit saves, reopens and clears explicitly',()=>{
 const d=createDocument('writer','m10-decoration'),p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');p.runs=[{type:'text',id:'r',text:'before text after'}];
 const bytes=writeWriterDocx(d),source=openWriterDocx(bytes,d.documentId,d.title),s=new DocumentSession(source.document),id=para(s).id;
 const shade={kind:'rgba',red:255,green:242,blue:168,alpha:255} as const;
 s.execute(formatWriterRange(s.snapshot(),range(id,7,id,11),{writerStrike:true,writerShading:shade},'decorate'));
 const output=saveWriterDocx(source,s.snapshot().document),reopened=openWriterDocx(output,d.documentId,d.title),q=reopened.document.sections[0]!.blocks[0]!;assert.equal(q.type,'paragraph');
 const run=q.runs.find(r=>r.type==='text'&&r.text==='text');assert.ok(run?.type==='text');assert.equal(run.style?.writerStrike,true);assert.deepEqual(run.style?.writerShading,shade);
 assert.equal(projectParagraph(q),'before text after');
});
test('M10 word and grapheme statistics count body and selected text, not paragraph separators',()=>{
 const d=createDocument('writer','counts'),p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');
 p.runs=[{type:'text',id:'r1',text:'Alpha beta'},{type:'line-break',id:'break'},{type:'text',id:'r2',text:'e\u0301 😀'}];
 const s=new DocumentSession(d);
 assert.deepEqual(writerStatistics(s.snapshot()),{words:3,characters:13,charactersNoSpaces:11,paragraphs:1});
 assert.deepEqual(writerStatistics(s.snapshot(),range(p.id,0,p.id,5)),{words:1,characters:5,charactersNoSpaces:5,paragraphs:1});
});
test('M10 fallback layout spreads whitespace on wrapped justified lines, not the final line',()=>{
 const font:FontMetrics={environmentId:'m10-layout',measure(text,request){const b=graphemeBoundaries(text);const clusters=b.slice(0,-1).map((start,i)=>({start,end:b[i+1]!,left:i*100,right:(i+1)*100}));return {advance:clusters.length*100,ascent:80,descent:20,actualFamily:request.family,clusters,clusterPrecision:'exact'};}};
 const d=createDocument('writer','m10-layout');d.defaultTextStyle={fontSize:100,fontFamily:'test'};
 d.sections[0]!.page={width:1100,height:1000,margins:{left:50,right:50,top:50,bottom:50}};
 const p=d.sections[0]!.blocks[0]!;assert.equal(p.type,'paragraph');p.runs=[{type:'text',id:'r',text:'aa bb ccc d'}];p.style={alignment:'justify'};
 const layout=layoutWriter(new DocumentSession(d).snapshot(),font),lines=layout.pages.flatMap(p=>p.lines);
 assert.equal(lines.length,2);assert.equal(lines[0]!.width,1000);assert.ok(lines[1]!.width<1000);
 assert.equal(lines.map(l=>l.fragments.map(f=>f.text).join('')).join(''),'aa bb ccc d');
 assert.ok(lines[0]!.carets.at(-1)!.x>lines[0]!.carets[0]!.x);
});
