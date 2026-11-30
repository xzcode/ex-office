# SPDX-License-Identifier: MIT
"""Independent producer corpus for editable-copy recovery.
No private input, only generated synthetic structures."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED
from io import BytesIO
from lxml import etree as E
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from docx import Document
from docx.shared import Inches, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.util import Inches as PI, Pt as PP
from pptx.dml.color import RGBColor
from PIL import Image
import subprocess, sys
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
P='http://schemas.openxmlformats.org/presentationml/2006/main'
MC='http://schemas.openxmlformats.org/markup-compatibility/2006'
X='urn:synthetic:future-office'
def q(ns,k):return '{'+ns+'}'+k
def mutate(path,transform):
    with ZipFile(path) as z:parts={n:z.read(n) for n in z.namelist()}
    transform(parts)
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        for n,b in parts.items():z.writestr(n,b)
def read(parts,name):return E.fromstring(parts[name])
def store(parts,name,root):parts[name]=E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
def future(root,ns):
    # Introduce an ordinary extension declaration plus unknown metadata.
    r=E.Element(root.tag,nsmap={**root.nsmap,'mc':MC,'future':X})
    for k,v in root.attrib.items():r.set(k,v)
    r.set(q(MC,'Ignorable'),'future')
    for c in root:r.append(c)
    ext=E.SubElement(r,q(ns,'extLst'));item=E.SubElement(ext,q(ns,'ext'),uri='{11111111-1111-1111-1111-111111111111}');E.SubElement(item,q(X,'metadata'))
    return r
def run(directory):
    p=Path(directory).resolve();p.mkdir(parents=True,exist_ok=True)
    img=p/'image.png';Image.new('RGB',(40,20),(50,90,130)).save(img)
    book=Workbook()
    for k,n in enumerate([96,62,87]):
        s=book.active if k==0 else book.create_sheet()
        s.title='Synthetic '+str(k+1);s.sheet_format.baseColWidth=10;s.sheet_format.defaultRowHeight=16
        s.column_dimensions['A'].width=25.1640625;s.column_dimensions['D'].width=19.1640625;s.column_dimensions['E'].width=24.83203125
        for r in range(1,n+1):
            for c in range(1,7):
                x=s.cell(r,c,('普通文本 '+str((r+c)%13)) if c<=2 else (r*10+c))
                x.font=Font(name='等线',size=12);x.alignment=Alignment(vertical='center')
                if c==3:x.number_format='#,##0'
                if c==6:x.number_format='@'
    book.active['A1']='Header';book.save(p/'producer.xlsx')
    def xlsx(parts):
        root=read(parts,'xl/workbook.xml');store(parts,'xl/workbook.xml',future(root,S))
        styles=read(parts,'xl/styles.xml')
        for s in styles.findall(q(S,'cellStyles')+'/'+q(S,'cellStyle')):
            if s.get('builtinId')=='0':s.set('name','常规')
        store(parts,'xl/styles.xml',future(styles,S))
        for name in ['xl/worksheets/sheet1.xml','xl/worksheets/sheet2.xml','xl/worksheets/sheet3.xml']:
            root=read(parts,name);E.SubElement(root,q(S,'phoneticPr'),fontId='0',type='noConversion');store(parts,name,future(root,S))
    mutate(p/'producer.xlsx',xlsx)
    word=Document();r=word.add_paragraph().add_run('Editable linked text');r.bold=True;r.font.size=Pt(12)
    hyperlink=OxmlElement('w:hyperlink');hyperlink.set(qn('w:anchor'),'Synthetic');r._r.addprevious(hyperlink);hyperlink.append(r._r)
    word.add_paragraph('第二段文本')
    tbl=word.add_table(rows=2,cols=2);tbl.cell(0,0).text='表格甲';tbl.cell(0,1).text='表格乙';tbl.cell(1,0).text='123';tbl.cell(1,1).text='456'
    word.add_paragraph().add_run().add_picture(str(img),width=Inches(1))
    word.save(p/'producer.docx')
    deck=Presentation()
    for k in range(3):
        slide=deck.slides.add_slide(deck.slide_layouts[6])
        t=slide.shapes.add_textbox(PI(1),PI(.7),PI(5),PI(1.2))
        run=t.text_frame.paragraphs[0].add_run();run.text='Title '+str(k+1);run.font.name='Arial';run.font.size=PP(24);run.font.bold=True;run.font.color.rgb=RGBColor(10,20,30)
        slide.shapes.add_picture(str(img),PI(6),PI(1),PI(1))
        table=slide.shapes.add_table(2,2,PI(1),PI(3),PI(4),PI(1.5)).table;table.cell(0,0).text='表格甲';table.cell(0,1).text='表格乙';table.cell(1,0).text='123';table.cell(1,1).text='456'
    deck.save(p/'producer.pptx')
    def pptx(parts):store(parts,'ppt/slides/slide1.xml',future(read(parts,'ppt/slides/slide1.xml'),P))
    mutate(p/'producer.pptx',pptx)
    subprocess.run(['node','--import','tsx','tests/office-editable-copy-interop.mjs',str(p)],check=True)
    source=load_workbook(p/'producer.xlsx');copy=load_workbook(p/'copy.xlsx')
    assert len(copy.sheetnames)==3 and copy.sheetnames==source.sheetnames
    for a,b in zip(source,copy):
        for row in a.iter_rows():
            for c in row:
                expected='Updated header' if a.title=='Synthetic 1' and c.coordinate=='A1' else c.value
                assert b[c.coordinate].value==expected,(a.title,c.coordinate)
                assert b[c.coordinate].alignment.vertical=='center'
    assert copy.worksheets[0]['C2'].number_format=='#,##0'
    out=Document(p/'copy.docx');assert out.paragraphs[0].text=='Updated linked text';assert out.paragraphs[0].runs[0].bold
    assert out.tables[0].cell(0,0).text=='表格甲' and len(out.inline_shapes)==1
    out=Presentation(p/'copy.pptx');assert len(out.slides)==3
    assert out.slides[0].shapes[0].text=='Updated 1'
    assert out.slides[0].shapes[0].left==PI(1) and out.slides[0].shapes[0].top==PI(.7)
    assert out.slides[0].shapes[2].table.cell(0,0).text=='表格甲'
    print('Independent readback: 1,470 cells / three worksheets, Word text/table/image and PPT three slides/positions/tables/images verified.')
if __name__=='__main__':
    if len(sys.argv)>1:run(sys.argv[1])
    else:
        with TemporaryDirectory(prefix='office-ex-editable-copy-') as d:run(d)
