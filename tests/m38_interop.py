# SPDX-License-Identifier: MIT
"""Independent XlsxWriter named formulas and openpyxl native readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from math import isclose
import subprocess
import xlsxwriter
from openpyxl import load_workbook
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    source=root/'names-source.xlsx'
    book=xlsxwriter.Workbook(source)
    data=book.add_worksheet('Data')
    other=book.add_worksheet('Other')
    data.write_column('A1',[10,20,30])
    book.define_name('Amounts','=Data!$A$1:$A$3')
    book.define_name('Rate','=0.1')
    book.define_name('Other!Rate','=0.2')
    book.define_name('DoubleIt','=_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)')
    data.write_formula('B1','=SUM(Amounts)',None,60)
    data.write_dynamic_array_formula('B2','=DoubleIt(A1)',None,20)
    other.write_formula('A1','=Rate',None,0.2)
    book.close()
    subprocess.run(['node','--import','tsx','tests/m38-interop.mjs',str(root)],check=True)
    target=root/'names-edited.xlsx'
    before=load_workbook(source)
    after=load_workbook(target)
    values=load_workbook(target,data_only=True)
    assert before.defined_names['Amounts'].attr_text==after.defined_names['Amounts'].attr_text
    assert before.defined_names['DoubleIt'].attr_text==after.defined_names['DoubleIt'].attr_text
    assert after['Other'].defined_names['Rate'].attr_text=='0.2'
    assert values['Data']['B1'].value==70
    assert values['Data']['B2'].value==40
    assert isclose(values['Other']['A1'].value,0.2)
    with ZipFile(source) as a,ZipFile(target) as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:
                assert a.read(name)==b.read(name),name
        ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        tree=ET.fromstring(b.read('xl/workbook.xml'))
        assert len(tree.findall('m:definedNames/m:definedName',ns))==4
    renamed=load_workbook(root/'names-renamed.xlsx')
    assert 'RenamedAmounts' in renamed.defined_names and 'Amounts' not in renamed.defined_names
    assert renamed['Data']['B1'].value=='=SUM(RenamedAmounts)'
    with ZipFile(root/'names-renamed.xlsx') as z:
        root_app=ET.fromstring(z.read('docProps/app.xml'))
        ns_app={'ep':'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties','vt':'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'}
        assert [e.text for e in root_app.findall('ep:TitlesOfParts/vt:vector/vt:lpstr',ns_app)]==['Data','Other','RenamedAmounts']
print('PASS M38 independently authored global/local names, LAMBDA and native cache readback')
