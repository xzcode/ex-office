# SPDX-License-Identifier: MIT
"""Independent producer and readback: ordinary XLSX native filter/table,
DOCX and PPTX text workflows. No private user fixtures."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from openpyxl import Workbook,load_workbook
from openpyxl.worksheet.table import Table,TableStyleInfo
from docx import Document
from pptx import Presentation
from pptx.util import Inches
import subprocess

def verify(directory):
    p=Path(directory)
    for stem in ['native-filter','native-table']:
        w=Workbook();s=w.active
        s.title='Sales data'
        for row in [['Region','Amount'],['East',10],['West',30],['East',20]]:s.append(row)
        if stem=='native-filter':
            s.auto_filter.ref='A1:B4';s.auto_filter.add_filter_column(0,['East']);s.row_dimensions[3].hidden=True
        else:
            table=Table(displayName='SalesTable',ref='A1:B4')
            table.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showFirstColumn=False,showLastColumn=False,showRowStripes=True,showColumnStripes=False)
            s.add_table(table)
        w.save(p/(stem+'.xlsx'))
    d=Document()
    a=d.add_paragraph()
    a.add_run('Alpha').bold=True
    a.add_run(' keep ').italic=True
    a.add_run('Alpha').underline=True
    d.add_paragraph('Alpha')
    d.save(p/'m9-text.docx')
    d=Presentation()
    for texts in [('Alpha',' keep ','Alpha'),('Alpha',)]:
        s=d.slides.add_slide(d.slide_layouts[6])
        t=s.shapes.add_textbox(Inches(1),Inches(1),Inches(5),Inches(1)).text_frame.paragraphs[0]
        for i,text in enumerate(texts):
            run=t.add_run();run.text=text
            if i==0:run.font.bold=True
            if i==1:run.font.italic=True
    d.save(p/'m9-text.pptx')
    subprocess.run(['node','--import','tsx','tests/m9-native-interop.mjs',str(p)],check=True)
    for stem in ['native-filter','native-table']:
        updated=load_workbook(p/(stem+'-edited.xlsx')).active
        assert updated['B4'].value==99
        if stem=='native-filter':
            assert updated.auto_filter.ref=='A1:B4'
            assert updated.auto_filter.filterColumn[0].filters.filter==['East']
            assert updated.row_dimensions[3].hidden
        else:
            assert 'SalesTable' in updated.tables
            assert updated.tables['SalesTable'].tableStyleInfo.name=='TableStyleMedium2'
            with ZipFile(p/(stem+'.xlsx')) as a,ZipFile(p/(stem+'-edited.xlsx')) as b:
                for part in a.namelist():
                    if part.startswith('xl/tables/') or part.startswith('xl/worksheets/_rels/'):
                        assert a.read(part)==b.read(part),part
        cleared=load_workbook(p/(stem+'-cleared.xlsx')).active
        assert cleared['B4'].value==99 and not cleared.row_dimensions[3].hidden
        if stem=='native-filter':assert not cleared.auto_filter.ref
        else:assert 'SalesTable' in cleared.tables
    d=Document(p/'m9-text-edited.docx')
    assert d.paragraphs[0].text=='Beta keep Beta' and d.paragraphs[1].text=='Beta'
    assert any(r.italic and ' keep ' in r.text for r in d.paragraphs[0].runs)
    ppt=Presentation(p/'m9-text-edited.pptx')
    assert ppt.slides[0].shapes[0].text=='Beta keep Beta' and ppt.slides[1].shapes[0].text=='Beta'
    assert any(r.font.italic and ' keep ' in r.text for r in ppt.slides[0].shapes[0].text_frame.paragraphs[0].runs)
    print('M9 independent native data/text interop passed')

if __name__=='__main__':
    with TemporaryDirectory(prefix='ex-office-m9-') as temp:verify(temp)
