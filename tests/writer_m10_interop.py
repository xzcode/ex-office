# SPDX-License-Identifier: MIT
"""Independent python-docx source and readback, not physical Word rendering."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_COLOR_INDEX, WD_LINE_SPACING
from docx.oxml.ns import qn
from PIL import Image
import subprocess
def run(directory):
    p=Path(directory)
    d=Document()
    d.add_heading('Native heading',level=1)
    r=d.add_paragraph().add_run('Independent highlighted text')
    r.font.highlight_color=WD_COLOR_INDEX.YELLOW
    table=d.add_table(rows=2,cols=2)
    table.style='Table Grid'
    table.cell(0,0).text='A';table.cell(0,1).text='B'
    table.cell(1,0).text='C';table.cell(1,1).text='D'
    img=p/'picture.png';Image.new('RGB',(80,60),(64,128,192)).save(img)
    d.add_picture(str(img),width=Pt(120))
    script=d.add_paragraph()
    script.add_run('H')
    script.add_run('2').font.subscript=True
    script.add_run('O x')
    script.add_run('2').font.superscript=True
    d.save(p/'m10-independent.docx')
    subprocess.run(['node','--import','tsx','tests/writer-m10-interop.mjs',str(p)],check=True)
    result=Document(p/'m10-independent-edited.docx')
    assert result.paragraphs[0].text=='Native heading' and result.paragraphs[0].style.name=='Heading 1'
    assert result.paragraphs[1].text=='Independent highlighted text'
    assert result.paragraphs[1]._p.pPr.find(qn('w:outlineLvl')).get(qn('w:val'))=='1'
    assert result.paragraphs[1].runs[0].font.highlight_color==WD_COLOR_INDEX.TURQUOISE
    assert result.paragraphs[1].paragraph_format.line_spacing_rule==WD_LINE_SPACING.AT_LEAST
    assert result.paragraphs[1].paragraph_format.line_spacing==Pt(24)
    assert [col.width for col in result.tables[0].columns]==[Pt(180),Pt(180)]
    assert [c.text for row in result.tables[0].rows for c in row.cells]==['A','B','C','D']
    assert result.inline_shapes[0].height==Pt(60) and result.inline_shapes[0].width==Pt(80)
    script=result.paragraphs[-1]
    assert script.text=='H2O x2'
    assert script.runs[1].font.subscript is True
    assert script.runs[3].font.superscript is False
    with ZipFile(p/'m10-independent.docx') as a,ZipFile(p/'m10-independent-edited.docx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name!='word/document.xml':assert a.read(name)==b.read(name),name
    styles_result=Document(p/'m16-independent-styles.docx')
    custom=styles_result.styles['EX Custom Heading']
    assert custom.font.size==Pt(21) and custom.font.underline is True
    assert styles_result.paragraphs[1].style.name=='EX Custom Heading'
    assert styles_result.paragraphs[1].runs[0].style.name=='EX Custom Accent'
    assert styles_result.styles['EX Custom Accent'].font.size==Pt(21)
    with ZipFile(p/'m10-independent.docx') as a,ZipFile(p/'m16-independent-styles.docx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name not in ('word/document.xml','word/styles.xml','word/stylesWithEffects.xml'):
                assert a.read(name)==b.read(name),name
        for name in ('word/styles.xml','word/stylesWithEffects.xml'):
            if name in b.namelist():
                assert b'OexStyle-InteropParagraph' in b.read(name)
                assert b'OexStyle-InteropCharacter' in b.read(name)
    managed=Document(p/'m16-independent-managed.docx')
    assert managed.styles['EX Renamed Heading'].font.size==Pt(25)
    assert managed.paragraphs[1].style.name=='EX Renamed Heading'
    assert managed.paragraphs[1].runs[0].style.name=='EX Custom Accent'
    assert 'EX Unused' not in [style.name for style in managed.styles]
    with ZipFile(p/'m16-independent-styles.docx') as a,ZipFile(p/'m16-independent-managed.docx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name not in ('word/document.xml','word/styles.xml','word/stylesWithEffects.xml'):
                assert a.read(name)==b.read(name),name
        for name in ('word/styles.xml','word/stylesWithEffects.xml'):
            if name in b.namelist():
                assert b'OexStyle-InteropUnused' not in b.read(name)
                assert b'EX Renamed Heading' in b.read(name)
    floating=Document(p/'m16-independent-floating.docx')
    anchors=floating._element.xpath('.//wp:anchor')
    assert len(anchors)==1
    anchor=anchors[0]
    assert anchor.find(qn('wp:wrapSquare')).get('wrapText')=='right'
    assert anchor.find(qn('wp:positionH')).get('relativeFrom')=='column'
    assert anchor.find(qn('wp:positionH')).find(qn('wp:posOffset')).text==str(20*12700)
    assert anchor.find(qn('wp:positionV')).get('relativeFrom')=='paragraph'
    assert anchor.find(qn('wp:positionV')).find(qn('wp:posOffset')).text==str(12*12700)
    assert anchor.get('distR')==str(6*12700)
    assert anchor.find(qn('wp:extent')).get('cx')==str(120*12700)
    assert anchor.find(qn('wp:extent')).get('cy')==str(90*12700)
    assert len(floating.inline_shapes)==0
    with ZipFile(p/'m10-independent.docx') as a,ZipFile(p/'m16-independent-floating.docx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name!='word/document.xml':assert a.read(name)==b.read(name),name
    print('PASS M16: independent floating anchor, square wrap, native coordinates and unchanged media')
    print('PASS M16: native rename, update, unused deletion after reopen in both style parts')
    print('PASS M16.4: independently read reusable paragraph/character styles and preserved unrelated source parts')
    print('PASS M10: independent native heading/highlight, spacing, table, picture and source-part preservation')
if __name__=='__main__':
    with TemporaryDirectory(prefix='ex-office-m10-') as tmp:run(tmp)
