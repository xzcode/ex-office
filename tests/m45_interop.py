# SPDX-License-Identifier: MIT
"""Independent ordinary XLSX authoring and both modern/legacy readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
import subprocess
from openpyxl import Workbook, load_workbook
import xlrd
with TemporaryDirectory() as tmp:
    p=Path(tmp)
    w=Workbook();s=w.active;s.title='Data'
    rows={1:['001,"East, West",=1+1'],2:['009,South,2'],4:['ID','Name'],5:['a','First'],6:['A','Duplicate'],7:['b','Other'],9:['  A    B \t '],11:['Alice Smith','Alice'],12:['Bob Jones','Bob'],13:['Carol White'],15:['Name','Amount'],16:[10,20],19:[2,3,'=A19*B19']}
    for row,items in rows.items():
        for col,v in enumerate(items,1):s.cell(row,col,v)
    other=w.create_sheet('Other');other.append(['Name','Amount']);other.append([30,40])
    w.save(p/'external.xlsx')
    subprocess.run(['node','--import','tsx','tests/m45-interop.mjs',str(p)],check=True)
    modern=load_workbook(p/'edited.xlsx');m=modern['Data'];cache=load_workbook(p/'edited.xlsx',data_only=True)['Data']
    assert m['A1'].value=='001' and m['C1'].value=='=1+1' and m['C1'].data_type=='s'
    assert m['A6'].value=='b' and m['A7'].value is None
    assert m['A9'].value=='A B' and m['B13'].value=='Carol'
    assert m['D16'].value==40 and m['E16'].value==60
    assert m['A19'].value==10 and cache['C19'].value==30 and m['C23'].value==20
    old=xlrd.open_workbook(p/'edited.xls').sheet_by_name('Data')
    assert old.cell_value(0,0)=='001' and old.cell_value(0,2)=='=1+1'
    assert old.cell_value(12,1)=='Carol' and old.cell_value(15,4)==60
    assert old.cell_value(18,0)==10 and old.cell_value(18,2)==30 and old.cell_value(22,2)==20
print('PASS M45 independently authored data source and native XLSX/BIFF8 result and formula-cache readback')
