# SPDX-License-Identifier: MIT
"""Independent workbook authorship/readback; ElementTree XML value oracle."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import subprocess
import xlsxwriter
from openpyxl import load_workbook
import xlrd
from xlrd.formula import func_defs
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            s=book.add_worksheet('Links');s.write('A1','#B3');s.write('A2','<root><v>one</v><v>two</v></root>')
            s.write_formula('C1','=HYPERLINK(A1,"Target")',None,'Target')
            s.write_formula('C2','=INFO("recalc")',None,'Automatic')
            s.write_formula('C3','=ECMA.CEILING(-7,2)',None,-6)
            s.write_dynamic_array_formula('C4:C5','=_xlfn.FILTERXML(A2,"//v")',None,'one')
            s.write('C5','two')
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m52-links-xml-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        src=root/f'source-{system}.xlsx';dst=root/f'edited-{system}.xlsx'
        a=load_workbook(src);b=load_workbook(dst);v=load_workbook(dst,data_only=True)
        for coord,expected in [('C1','Target'),('C2','Automatic'),('C3',-6)]:
            assert a['Links'][coord].value==b['Links'][coord].value
            assert v['Links'][coord].value==expected
        assert b['Links']['C4'].value.ref=='C4:C5'
        assert b['Links']['C4'].value.text=='=_xlfn.FILTERXML(A2,"//v")'
        results=[e.text for e in ET.fromstring(b['Links']['A2'].value).findall('.//v')]
        assert [v['Links']['C4'].value,str(v['Links']['C5'].value)]==results
        assert b['Other']['A1'].value=='preserve'
        a.close();b.close();v.close()
        with ZipFile(src) as before,ZipFile(dst) as after:
            assert set(before.namelist())==set(after.namelist())
            for name in before.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml','xl/sharedStrings.xml']:assert before.read(name)==after.read(name),name
    old=xlrd.open_workbook(root/'legacy.xls').sheet_by_index(0)
    assert old.cell_value(0,0)=='Target' and old.cell_value(1,0)=='Automatic'
    assert func_defs[359][0]=='HYPERLINK' and func_defs[244][0]=='INFO'
print('PASS M52h independently authored XLSX hyperlink/INFO/ECMA/FILTERXML, dynamic XML edited caches and two BIFF8 function IDs')
