# SPDX-License-Identifier: MIT
"""Independent XLSX authorship and XLSX/XLS formula/cache readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import subprocess
import xlsxwriter
from openpyxl import load_workbook
import xlrd
from xlrd.formula import func_defs
cases=[
 ('=SUBTOTAL(109,A1:A5)',13,16),
 ('=_xlfn.AGGREGATE(14,6,A1:A5,2)',4,5),
 ('=LOOKUP(3.5,A1:A5)',3,2),
 ('=DOLLAR(1234.567,2)','$1,234.57','$1,234.57'),
]
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            s=book.add_worksheet('Data')
            s.write_column('A1',[1,2,3,4,5]);s.set_row(1,None,None,{'hidden':True})
            for row,(formula,value,_) in zip([0,1,2,6],cases):s.write_formula(row,4,formula,None,value)
            s.write_dynamic_array_formula('E4:F5','=_xlfn.TEXTSPLIT("a,b;c,d",",",";")',None,'a')
            s.write('F4','b');s.write('E5','c');s.write('F5','d')
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m52-utility-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        source=root/f'source-{system}.xlsx';path=root/f'edited-{system}.xlsx'
        a=load_workbook(source);b=load_workbook(path);v=load_workbook(path,data_only=True)
        for row,(formula,_,expected) in zip([1,2,3,7],cases):
            assert a['Data'].cell(row,5).value==b['Data'].cell(row,5).value,formula
            assert v['Data'].cell(row,5).value==expected,(formula,v['Data'].cell(row,5).value)
        assert b['Data'].row_dimensions[2].hidden
        assert b['Data']['E4'].value.ref=='E4:F5'
        assert b['Data']['E4'].value.text=='=_xlfn.TEXTSPLIT("a,b;c,d",",",";")'
        assert [v['Data'][k].value for k in ['E4','F4','E5','F5']]==['a','b','c','d']
        assert b['Other']['A1'].value=='preserve'
        a.close();b.close();v.close()
        with ZipFile(source) as a,ZipFile(path) as b:
            assert set(a.namelist())==set(b.namelist())
            for name in a.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert a.read(name)==b.read(name),name
    old=xlrd.open_workbook(root/'legacy.xls',formatting_info=True).sheet_by_index(0)
    assert old.cell_value(0,1)==4 and old.cell_value(1,1)=='$1,234.57'
    assert old.rowinfo_map[1].hidden and func_defs[344][0]=='SUBTOTAL' and func_defs[13][0]=='DOLLAR'
print('PASS M52d independent XLSX/XLS: hidden rows, aggregate caches, lookup, text spill and two date systems')
