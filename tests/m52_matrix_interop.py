# SPDX-License-Identifier: MIT
"""Independent XlsxWriter producer and openpyxl/xlrd readback.
Closed-form matrix and regression expected values, not a Microsoft Excel run."""
from pathlib import Path
from tempfile import TemporaryDirectory
from math import isclose
from zipfile import ZipFile
import subprocess
import xlsxwriter
from openpyxl import load_workbook
import xlrd
from xlrd.formula import func_defs
arrays=[
 ('J3:K4','=MINVERSE(A1:B2)',[-2,1,1.5,-.5]),
 ('J6:J7','=MMULT(A1:B2,C1:C2)',[17,39]),
 ('J9:K10','=_xlfn.MUNIT(2)',[1,0,0,1]),
 ('J12:J14','=FREQUENCY(E1:E5,F1:F2)',[2,2,1]),
 ('J16:K16','=LINEST(H1:H4,G1:G4)',[2,1]),
 ('J18:K18','=LOGEST(I1:I4,G1:G4)',[2,1]),
 ('J20:J21','=TREND(H1:H4,G1:G4,{5;6})',[11,13]),
 ('J23:J24','=GROWTH(I1:I4,G1:G4,{5;6})',[32,64]),
]
from xlsxwriter.utility import xl_cell_to_rowcol
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            sheet=book.add_worksheet('Arrays')
            for c,v in enumerate([[1,3],[2,4],[5,6],[],[1,2,3,4,9],[2,4],[1,2,3,4],[3,5,7,9],[2,4,8,16]]):
                if v:sheet.write_column(0,c,v)
            sheet.write_formula('J1','=MDETERM(A1:B2)',None,-2)
            for ref,formula,values in arrays:
                sheet.write_dynamic_array_formula(ref,formula,None,values[0])
                a,b=ref.split(':')
                r,c=xl_cell_to_rowcol(a);r2,c2=xl_cell_to_rowcol(b)
                for i,value in enumerate(values):
                    if i:sheet.write_number(r+i//(c2-c+1),c+i%(c2-c+1),value)
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m52-matrix-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        original=root/f'source-{system}.xlsx';edited=root/f'edited-{system}.xlsx'
        with edited.open('rb') as f:
            a=load_workbook(f,data_only=False);s=a['Arrays']
            assert s['J1'].value=='=MDETERM(A1:B2)' and a['Other']['A1'].value=='preserve'
            for ref,formula,_ in arrays:
                v=s[ref.split(':')[0]].value
                assert v.ref==ref and v.text==formula,(ref,v.ref,v.text,formula)
            a.close()
        with edited.open('rb') as f:
            a=load_workbook(f,data_only=True);s=a['Arrays']
            assert isclose(s['J1'].value,-2)
            for ref,formula,values in arrays:
                if formula.startswith('=MMULT'):values=[18,42]
                if formula.startswith('=FREQUENCY'):values=[3,2,0]
                actual=[cell.value for row in s[ref] for cell in row]
                assert len(actual)==len(values) and all(isclose(x,y,rel_tol=1e-9,abs_tol=1e-10) for x,y in zip(actual,values)),(formula,actual,values)
            a.close()
        with ZipFile(original) as a,ZipFile(edited) as b:
            assert set(a.namelist())==set(b.namelist())
            for name in a.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert a.read(name)==b.read(name),name
    old=xlrd.open_workbook(root/'legacy.xls').sheet_by_index(0)
    assert old.cell_value(0,3)==-2 and func_defs[163][0]=='MDETERM'
print('PASS M52b independent matrix/regression XLSX dynamic arrays, edited caches, both date systems, preserved source parts and native BIFF8 determinant')
