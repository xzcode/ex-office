# SPDX-License-Identifier: MIT
"""Independent file producers/readers; this does not execute Microsoft Excel."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import subprocess
from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900
import xlrd

with TemporaryDirectory() as directory:
    root = Path(directory)
    for system in ['1900', '1904']:
        book = Workbook()
        book.epoch = CALENDAR_MAC_1904 if system == '1904' else CALENDAR_WINDOWS_1900
        sheet = book.active
        for row, value in enumerate([10, 20, 30], 1):
            sheet.cell(row, 1, value)
            sheet.cell(row, 2, value * 10)
        formulas = [
            '=_xlfn.IFNA(_xlfn.XLOOKUP(20,A1:A3,B1:B3),-1)',
            '=_xlfn.STDEV.S(A1:A3)',
            '=DATE(1904,1,2)',
            '=YEAR(D3)',
            '=_xlfn.DAYS(DATE(2024,3,1),DATE(2024,2,28))',
            '=_xlfn.MAXIFS(B1:B3,A1:A3,">15")',
        ]
        for row, formula in enumerate(formulas, 1):
            sheet.cell(row, 4, formula)
        book.save(root / f'independent-{system}.xlsx')

    subprocess.run(['node', '--import', 'tsx', 'tests/m31-formula-interop.mjs', str(root)], check=True)
    for system in ['1900', '1904']:
        path = root / f'edited-{system}.xlsx'
        data = load_workbook(path, data_only=True).active
        assert [data.cell(row, 4).value for row in range(1, 7)] == [250, 10, 1 if system == '1904' else 1463, 1904, 2, 300]
        formulas = load_workbook(path, data_only=False).active
        assert formulas['D1'].value == '=_xlfn.IFNA(_xlfn.XLOOKUP(20,A1:A3,B1:B3),-1)'
        assert formulas['D5'].value == '=_xlfn.DAYS(DATE(2024,3,1),DATE(2024,2,28))'
        with ZipFile(root / f'independent-{system}.xlsx') as before, ZipFile(path) as after:
            assert set(before.namelist()) == set(after.namelist())
            for name in before.namelist():
                if name != 'xl/worksheets/sheet1.xml':
                    assert before.read(name) == after.read(name), name
        legacy = xlrd.open_workbook(root / f'legacy-{system}.xls')
        assert legacy.datemode == (1 if system == '1904' else 0)
        sheet = legacy.sheet_by_index(0)
        assert [sheet.cell_value(row, 0) for row in range(8)] == [1 if system == '1904' else 1463, 1904, 8, -1.48, 2, 500, 20, 4]
        assert sheet.cell(8, 0).ctype == xlrd.XL_CELL_BOOLEAN and sheet.cell_value(8, 0) == 1
        assert sheet.cell(9, 0).ctype == xlrd.XL_CELL_ERROR and sheet.cell_value(9, 0) == 42
        xlsx = load_workbook(root / f'legacy-{system}.xlsx', data_only=True).active
        assert [xlsx.cell(row, 1).value for row in range(1, 9)] == [sheet.cell_value(row, 0) for row in range(8)]
        assert xlsx['A9'].value is True and xlsx['A10'].value == '#N/A'

print('PASS M31 independent XLS/XLSX formula/cache types, date systems, future prefixes and source-part preservation (no reference Excel execution)')
