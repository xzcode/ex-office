# SPDX-License-Identifier: MIT
"""Independent openpyxl/python-pptx producer and readback for M17/M18."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from pptx import Presentation
from pptx.util import Inches
import subprocess

def run(directory):
    p = Path(directory).resolve()
    book = Workbook()
    sheet = book.active
    sheet.title = 'Report'
    sheet['A1'] = 2
    sheet['A1'].font = Font(name='Calibri', size=11, bold=True)
    sheet['A1'].number_format = '0.00'
    sheet['B1'] = '=A1*3'
    sheet['D1'] = '=Report!A1'
    other = book.create_sheet('Other')
    other['A1'] = 99
    book.save(p/'independent.xlsx')
    deck = Presentation()
    for n in range(1,4):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = f'Slide {n}'
    deck.save(p/'independent.pptx')
    subprocess.run(['node','--import','tsx','tests/m17-m19-interop.mjs',str(p)],check=True)
    result = load_workbook(p/'independent-edited.xlsx')
    assert result.sheetnames == ['Report','M17 Copy','Other']
    for name in ['Report','M17 Copy']:
        s=result[name]
        assert [s[f'A{n}'].value for n in range(1,5)] == [2,4,6,8]
        assert s['B1'].value == '=A1*3'
        assert s['C1'].value == 6 and s['C1'].data_type=='n'
        assert s['C1'].font.bold and s['C1'].number_format=='0.00'
    assert result['M17 Copy']['D1'].value in ("='M17 Copy'!A1","=M17 Copy!A1")
    assert result['Other']['A1'].value==99
    assert load_workbook(p/'independent-edited.xlsx',data_only=True)['M17 Copy']['B1'].value==6
    hidden = Presentation(p/'independent-hidden.pptx')
    assert len(hidden.slides)==3
    assert hidden.slides[1]._element.get('show')=='0'
    assert [s.shapes[0].text for s in hidden.slides]==['Slide 1','Slide 2','Slide 3']
    with ZipFile(p/'independent.pptx') as a,ZipFile(p/'independent-hidden.pptx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name!='ppt/slides/slide2.xml':assert a.read(name)==b.read(name),name
    portrait=Presentation(p/'independent-portrait.pptx')
    assert portrait.slide_width==6858000 and portrait.slide_height==9144000
    assert portrait.slides[1]._element.get('show')=='0'
    assert portrait.slides[0].shapes[0].left==Inches(1)
    from xml.etree import ElementTree as ET
    object_hidden=Presentation(p/'independent-object-hidden.pptx')
    assert len(object_hidden.slides[0].shapes)==1
    assert object_hidden.slides[0].shapes[0].text=='Slide 1'
    assert object_hidden.slides[0].shapes[0]._element.xpath('.//p:cNvPr')[0].get('hidden')=='1'
    with ZipFile(p/'independent.pptx') as a,ZipFile(p/'independent-object-hidden.pptx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name!='ppt/slides/slide1.xml':assert a.read(name)==b.read(name),name
        original=ET.fromstring(a.read('ppt/slides/slide1.xml'))
        edited=ET.fromstring(b.read('ppt/slides/slide1.xml'))
        ns={'p':'http://schemas.openxmlformats.org/presentationml/2006/main'}
        node=edited.find('.//p:sp/p:nvSpPr/p:cNvPr',ns)
        assert node.attrib.pop('hidden')=='1'
        assert ET.tostring(original)==ET.tostring(edited)
    print('PASS M25: independent native hidden object retains content and unrelated source package bytes')
    named=Presentation(p/'independent-renamed.pptx')
    assert named.slides[0].shapes[0].name=='M28 independent 名称'
    assert named.slides[0].shapes[0].text=='Slide 1'
    with ZipFile(p/'independent.pptx') as a,ZipFile(p/'independent-renamed.pptx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name!='ppt/slides/slide1.xml':assert a.read(name)==b.read(name),name
        original=ET.fromstring(a.read('ppt/slides/slide1.xml'))
        edited=ET.fromstring(b.read('ppt/slides/slide1.xml'))
        before=original.find('.//p:sp/p:nvSpPr/p:cNvPr',ns)
        after=edited.find('.//p:sp/p:nvSpPr/p:cNvPr',ns)
        after.set('name',before.get('name'))
        assert ET.tostring(original)==ET.tostring(edited)
    print('PASS M28: independent native object rename changes only the name attribute')

    print('PASS M17/M18: independent native XLSX copy/series/paste and PPTX hidden slide/portrait source readback')

if __name__=='__main__':
    with TemporaryDirectory(prefix='ex-office-m17-19-') as tmp:run(tmp)
