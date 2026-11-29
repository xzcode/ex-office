# SPDX-License-Identifier: MIT
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED
from io import BytesIO
from lxml import etree
from openpyxl import Workbook, load_workbook
from PIL import Image
from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.dml import MSO_THEME_COLOR_INDEX
import subprocess,sys
def run(directory):
    p=Path(directory).resolve();p.mkdir(parents=True,exist_ok=True)
    d=Document();d.add_heading('需求文档',0);d.add_heading('一、功能概述',1)
    paragraph=d.add_paragraph();r=paragraph.add_run('普通文档');r.bold=True;r.font.size=Pt(12);r.font.color.theme_color=MSO_THEME_COLOR_INDEX.ACCENT_1
    r.font.name='Calibri';fonts=r._r.rPr.rFonts;fonts.set(qn('w:asciiTheme'),'minorHAnsi');fonts.set(qn('w:hAnsiTheme'),'minorHAnsi');fonts.set(qn('w:hint'),'default')
    r.font.strike=True
    shade=OxmlElement('w:shd');shade.set(qn('w:val'),'clear');shade.set(qn('w:fill'),'EFF0F1');r._r.rPr.append(shade)
    proof=OxmlElement('w:noProof');r._r.rPr.append(proof)
    marker=OxmlElement('w:lastRenderedPageBreak');r._r.insert(1,marker)
    start=OxmlElement('w:proofErr');start.set(qn('w:type'),'spellStart');r._r.addprevious(start)
    end=OxmlElement('w:proofErr');end.set(qn('w:type'),'spellEnd');r._r.addnext(end)
    paragraph._p.set(qn('w14:paraId'),'11112222');paragraph._p.set(qn('w14:textId'),'33334444')
    paragraph.add_run(' 的正文及样式。')
    bookmark=OxmlElement('w:bookmarkStart');bookmark.set(qn('w:id'),'41');bookmark.set(qn('w:name'),'ReportSection');paragraph._p.insert(0,bookmark)
    bookmark_end=OxmlElement('w:bookmarkEnd');bookmark_end.set(qn('w:id'),'41');paragraph._p.append(bookmark_end)
    pstyle=OxmlElement('w:pStyle');pstyle.set(qn('w:val'),'9999');paragraph._p.get_or_add_pPr().insert(0,pstyle)
    sect=d.sections[0]._sectPr;sect.remove(sect.find(qn('w:pgMar')))
    d.add_heading('二、用户角色',1);listed=d.add_paragraph('用户可以编辑和保存普通文档。')
    numbering=d.part.numbering_part.element
    abstract=OxmlElement('w:abstractNum');abstract.set(qn('w:abstractNumId'),'9876')
    level=OxmlElement('w:lvl');abstract.append(level)
    for key,value in [('numFmt','bullet'),('suff','tab'),('lvlText','•')]:
        child=OxmlElement('w:'+key);child.set(qn('w:val'),value);level.append(child)
    rp=OxmlElement('w:rPr');level.append(rp)
    for key,value in [('color','3370FF'),('sz','20')]:
        child=OxmlElement('w:'+key);child.set(qn('w:val'),value);rp.append(child)
    first_num=numbering.find(qn('w:num'));numbering.insert(list(numbering).index(first_num),abstract)
    instance=OxmlElement('w:num');instance.set(qn('w:numId'),'9876');aid=OxmlElement('w:abstractNumId');aid.set(qn('w:val'),'9876');instance.append(aid);numbering.append(instance)
    np=listed._p.get_or_add_pPr().get_or_add_numPr();np.get_or_add_numId().val=9876
    d.save(p/'ordinary-word.docx')
    # Independent XLSX and raster preview, joined into a synthetic Word
    # package without using Office EX's OOXML writers.
    book=Workbook();book.active['A1']='Independent workbook';book.active['B1']=42
    wb=BytesIO();book.save(wb);workbook=wb.getvalue()
    png=BytesIO();Image.new('RGB',(24,16),(51,112,255)).save(png,format='JPEG')
    preview=png.getvalue()
    W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    P='http://schemas.openxmlformats.org/package/2006/relationships'
    CT='http://schemas.openxmlformats.org/package/2006/content-types'
    V='urn:schemas-microsoft-com:vml';O='urn:schemas-microsoft-com:office:office'
    path=p/'ordinary-word.docx'
    with ZipFile(path) as z:parts={n:z.read(n) for n in z.namelist()}
    root=etree.fromstring(parts['word/document.xml'])
    body=root.find('{'+W+'}body')
    para=etree.fromstring(('<w:p xmlns:w="'+W+'" xmlns:r="'+R+'" xmlns:v="'+V+'" xmlns:o="'+O+'"><w:r><w:t>工作簿：</w:t></w:r><w:r><w:object w:dxaOrig="1800" w:dyaOrig="1200"><v:shape style="width:90pt;height:60pt"><v:imagedata r:id="rIndependentPreview"/></v:shape><o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" DrawAspect="Icon" r:id="rIndependentWorkbook"/></w:object></w:r><w:r><w:t xml:space="preserve"> 保留</w:t></w:r></w:p>').encode())
    body.insert(len(body)-1,para);parts['word/document.xml']=etree.tostring(root,encoding='UTF-8',xml_declaration=True)
    rels=etree.fromstring(parts['word/_rels/document.xml.rels'])
    for rid,kind,target in [('rIndependentPreview','image','media/independent-preview.png'),('rIndependentWorkbook','package','embeddings/independent.xlsx')]:
        etree.SubElement(rels,'{'+P+'}Relationship',Id=rid,Type=R+'/'+kind,Target=target)
    parts['word/_rels/document.xml.rels']=etree.tostring(rels,encoding='UTF-8',xml_declaration=True)
    types=etree.fromstring(parts['[Content_Types].xml'])
    for name,mime in [('/word/media/independent-preview.png','image/png'),('/word/embeddings/independent.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')]:
        etree.SubElement(types,'{'+CT+'}Override',PartName=name,ContentType=mime)
    parts['[Content_Types].xml']=etree.tostring(types,encoding='UTF-8',xml_declaration=True)
    parts['word/media/independent-preview.png']=preview
    parts['word/embeddings/independent.xlsx']=workbook
    with ZipFile(path,'w',compression=ZIP_DEFLATED) as z:
        for n,data in parts.items():z.writestr(n,data)

    subprocess.run(['node','--import','tsx','tests/writer-m7-document-compat.mjs',str(p)],check=True)
    edited=Document(p/'ordinary-word-edited.docx')
    assert edited.paragraphs[2].text=='已编辑文档 的正文及样式。'
    assert edited.paragraphs[2].runs[0].bold and edited.paragraphs[2].runs[0].font.size==Pt(12)
    assert edited.paragraphs[2].runs[0].font.strike is True
    assert edited.paragraphs[2].runs[0]._r.rPr.find(qn('w:shd')).get(qn('w:fill'))=='EFF0F1'
    assert edited.paragraphs[2]._p.pPr.pStyle.val=='9999'
    marked=edited.paragraphs[2]._p
    assert marked[1].tag==qn('w:bookmarkStart') and marked[1].get(qn('w:id'))=='41' and marked[1].get(qn('w:name'))=='ReportSection'
    assert marked[-1].tag==qn('w:bookmarkEnd') and marked[-1].get(qn('w:id'))=='41'
    assert edited.sections[0]._sectPr.find(qn('w:pgMar')) is None
    assert edited.paragraphs[4]._p.pPr.numPr.numId.val==9876
    assert edited.paragraphs[5].text=='更新工作簿： 保留'
    with ZipFile(p/'ordinary-word-edited.docx') as result:
        assert result.read('word/media/independent-preview.png')==preview
        nested=result.read('word/embeddings/independent.xlsx')
        assert nested==workbook and load_workbook(BytesIO(nested)).active['B1'].value==42
        xml=etree.fromstring(result.read('word/document.xml'))
        ole=xml.find('.//{'+O+'}OLEObject')
        assert ole.get('{'+R+'}id')=='rIndependentWorkbook' and ole.get('Type')=='Embed'

    with ZipFile(p/'ordinary-word.docx') as before,ZipFile(p/'ordinary-word-edited.docx') as after:
        for n in before.namelist():
            if n!='word/document.xml':assert before.read(n)==after.read(n),n
    print('Independent Chinese DOCX decoration, missing margin/style, minimal numbering, bookmark and embedded XLSX preservation passed')
if len(sys.argv)>1:run(sys.argv[1])
else:
    with TemporaryDirectory() as p:run(p)
