# SPDX-License-Identifier: MIT
"""Independent XLSX producer/readback and BIFF8 function-ID/cache validation."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from math import isclose, pi
import json
import subprocess
import xlsxwriter
import xlrd
from xlrd.formula import func_defs
from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter

with TemporaryDirectory() as tmp:
    root = Path(tmp)
    formulas = [
        '=PMT(0,A1,100)', '=DEC2HEX(A1+10,4)', '=_xlfn.BITLSHIFT(A1,40)',
        '=_xlfn.PERCENTILE.INC(A1:A5,0.5)', '=_xlfn.FORECAST.LINEAR(6,B1:B5,C1:C5)',
        '=IRR(G1:G3,0.2)', '=WORKDAY(DATE(2024,1,5),A1,H1:H2)',
        '=_xlfn.ISOWEEKNUM(DATE(2021,1,1))', '=GCD(A1:A5)', '=SUMSQ(A1:A5)',
        '=_xlfn.COVARIANCE.S(B1:B5,C1:C5)', '=BIN2DEC("1111111111")',
    ]
    expected = {f'{i+1}:4': formula for i,formula in enumerate(formulas)}
    (root/'expected.json').write_text(json.dumps(expected))
    for system in ['1900','1904']:
        offset = 1462 if system=='1904' else 0
        book = xlsxwriter.Workbook(root/f'source-{system}.xlsx', {'date_1904':system=='1904','use_future_functions':True})
        sheet = book.add_worksheet('Data')
        sheet.write_column('A1',[2,2,3,4,5])
        sheet.write_column('B1',[2,4,6,8,10])
        sheet.write_column('C1',[1,2,3,4,5])
        sheet.write_column('G1',[-100,0,121])
        sheet.write('H1',45299-offset)  # 2024-01-08 holiday.
        for i,formula in enumerate(formulas):
            sheet.write_formula(i,3,formula,None,0)
        book.close()
    subprocess.run(['node','--import','tsx','tests/m37-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        offset = 1462 if system=='1904' else 0
        path=root/f'edited-{system}.xlsx'
        before=load_workbook(root/f'source-{system}.xlsx').active
        after=load_workbook(path).active
        data=load_workbook(path,data_only=True).active
        values=[-25,'000E',4*2**40,4,12,0.1,45303-offset,53,1,70,5,-1]
        for i,expected_value in enumerate(values,1):
            address=f'D{i}'
            assert before[address].value==after[address].value,(address,before[address].value,after[address].value)
            value=data[address].value
            if isinstance(expected_value,str):
                assert value==expected_value,(address,value,expected_value)
            else:
                assert isinstance(value,(int,float)) and isclose(value,expected_value,rel_tol=1e-10,abs_tol=1e-10),(address,value,expected_value)
        with ZipFile(root/f'source-{system}.xlsx') as a, ZipFile(path) as b:
            assert set(a.namelist())==set(b.namelist())
            for name in a.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:
                    assert a.read(name)==b.read(name),name
    old=xlrd.open_workbook(root/'native.xls').sheet_by_index(0)
    for row,expected_value in enumerate([pi,-25,15,1,2,120]):
        assert isclose(old.cell_value(row,3),expected_value,rel_tol=1e-10,abs_tol=1e-10)
    ids=json.loads((root/'biff8-ids.json').read_text())
    assert len(ids)==42
    for name,identifier in ids.items():
        assert func_defs[identifier][0]==name,(name,identifier)
print('PASS M37 independent XLSX scalar formulas, 1900/1904 calendar caches, source part preservation and 42 BIFF8 function IDs')
