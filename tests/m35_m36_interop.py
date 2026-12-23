# SPDX-License-Identifier: MIT
"""Independent XlsxWriter native formulas, dynamic caches and openpyxl readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import subprocess
import xlsxwriter
from openpyxl import load_workbook

with TemporaryDirectory() as tmp:
    root = Path(tmp)
    book = xlsxwriter.Workbook(root / 'source.xlsx')
    sheet = book.add_worksheet('Arrays')
    sheet.write('J1', 3)
    sheet.write_dynamic_array_formula('A1:B2', '=TAKE(SEQUENCE(J1,2),-2)', None, 3)
    sheet.write_number('B1', 4); sheet.write_number('A2', 5); sheet.write_number('B2', 6)
    sheet.write_dynamic_array_formula('D1:E2', '=MAP(ANCHORARRAY(A1),LAMBDA(_xlpm.x,_xlpm.x*2))', None, 6)
    sheet.write_number('E1', 8); sheet.write_number('D2', 10); sheet.write_number('E2', 12)
    sheet.write_dynamic_array_formula('G1', '=REDUCE(0,ANCHORARRAY(D1),LAMBDA(_xlpm.acc,_xlpm.item,_xlpm.acc+_xlpm.item))', None, 36)
    sheet.write_dynamic_array_formula('A4:B5', '=SCAN(0,{1,2;3,4},LAMBDA(_xlpm.acc,_xlpm.item,_xlpm.acc+_xlpm.item))', None, 1)
    sheet.write_number('B4', 3); sheet.write_number('A5', 6); sheet.write_number('B5', 10)
    sheet.write_dynamic_array_formula('D4:E5', '=MAKEARRAY(2,2,LAMBDA(_xlpm.rr,_xlpm.cc,_xlpm.rr*_xlpm.cc))', None, 1)
    sheet.write_number('E4', 2); sheet.write_number('D5', 2); sheet.write_number('E5', 4)
    sheet.write_formula('G4', '=SUM(A4:B5)', None, 20)
    book.close()
    subprocess.run(['node', '--import', 'tsx', 'tests/m35-m36-interop.mjs', str(root)], check=True)
    values = load_workbook(root/'edited.xlsx', data_only=True).active
    assert [values[k].value for k in ['A1','B1','A2','B2']] == [5,6,7,8]
    assert [values[k].value for k in ['D1','E1','D2','E2','G1']] == [10,12,14,16,52]
    assert [values[k].value for k in ['A4','B4','A5','B5','D4','E4','D5','E5','G4']] == [1,3,6,10,1,2,2,4,20]
    formulas = load_workbook(root/'edited.xlsx').active
    assert formulas['A1'].value.ref == 'A1:B2'
    assert formulas['A1'].value.text == '=_xlfn.TAKE(_xlfn.SEQUENCE(J1,2),-2)'
    assert formulas['D1'].value.text == '=_xlfn.MAP(_xlfn.ANCHORARRAY(A1),_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2))'
    assert formulas['G4'].value == '=SUM(A4:B5)'
    with ZipFile(root/'source.xlsx') as before,ZipFile(root/'edited.xlsx') as after:
        assert before.read('xl/metadata.xml') == after.read('xl/metadata.xml')
        assert set(before.namelist()) == set(after.namelist())
        for name in before.namelist():
            if name not in ['xl/worksheets/sheet1.xml', 'xl/styles.xml']:
                assert before.read(name) == after.read(name), name
print('PASS M35/M36 independent dynamic array and higher-order formula interchange, dependent caches and scalar preservation')
