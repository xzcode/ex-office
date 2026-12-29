# SPDX-License-Identifier: MIT
"""Independent XLSX source/cache and dynamic-array readback, no Excel runtime."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from math import isclose
import subprocess
import xlsxwriter
from openpyxl import load_workbook
# SciPy integer-order special function fixtures for x=1.5 and 2.5.
cases=[
 ('=BESSELJ(A1,1)',.55793650791009952,.4970941024642741),
 ('=BESSELI(A1,1)',.98166642857790776,2.5167162452887006),
 ('=BESSELK(A1,1)',.2773878004568438,.073890816347747079),
 ('=BESSELY(A1,1)',-.4123086269739113,.14591813796678579),
]
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            s=book.add_worksheet('Engineering');s.write_number('A1',1.5)
            for i,(f,v,_) in enumerate(cases):s.write_formula(i,1,f,None,v)
            s.write_formula('B5','=_xlfn.FORMULATEXT(B1)',None,cases[0][0])
            s.write_dynamic_array_formula('B7:C8','=_xlfn.RANDARRAY(2,2,1,10,TRUE)',None,1)
            s.write_number('C7',2);s.write_number('B8',3);s.write_number('C8',4)
            s.write_formula('B10','=_xlfn.FORMULATEXT(Protected!A1)',None,'#N/A')
            other=book.add_worksheet('Protected');hidden=book.add_format({'hidden':True})
            other.write_formula('A1','=12345+67890',hidden,80235);other.protect()
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m52-engineering-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        src=root/f'source-{system}.xlsx';dst=root/f'edited-{system}.xlsx'
        a=load_workbook(src);b=load_workbook(dst);v=load_workbook(dst,data_only=True)
        for i,(f,_,e) in enumerate(cases,1):
            assert a['Engineering'].cell(i,2).value==b['Engineering'].cell(i,2).value,f
            assert isclose(v['Engineering'].cell(i,2).value,e,rel_tol=2e-10),f
        assert v['Engineering']['B5'].value==cases[0][0]
        assert v['Engineering']['B10'].value=='#N/A'
        assert b['Engineering']['B7'].value.ref=='B7:C8'
        assert b['Engineering']['B7'].value.text=='=_xlfn.RANDARRAY(2,2,1,10,TRUE)'
        for k in ['B7','C7','B8','C8']:
            value=v['Engineering'][k].value
            assert isinstance(value,int) and 1<=value<=10,(k,value)
        assert b['Other']['A1'].value=='preserve'
        a.close();b.close();v.close()
        with ZipFile(src) as before,ZipFile(dst) as after:
            assert set(before.namelist())==set(after.namelist())
            for name in before.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert before.read(name)==after.read(name),name
print('PASS M52e independent Bessel/FORMULATEXT/RANDARRAY source, caches, protection and dynamic arrays in both date systems')
