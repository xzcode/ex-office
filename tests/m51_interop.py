# SPDX-License-Identifier: MIT
"""Independent XLSX source, numeric/date/currency edits and XLSX/XLS readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from datetime import datetime
import subprocess
import xlsxwriter
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel, WINDOWS_EPOCH, MAC_EPOCH
import xlrd
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            sheet=book.add_worksheet('Data')
            sheet.write_number('A1',100,book.add_format({'num_format':'#,##0.00 "EUR"'}))
            sheet.write_number('B1',1,book.add_format({'num_format':'dd/mm/yyyy'}))
            sheet.write_formula('C1','=SUM(A1,1)',None,101)
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m51-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        path=root/f'edited-{system}.xlsx'
        a=load_workbook(path)
        s=a['Data']
        assert s['A1'].value==1234.5 and 'EUR' in s['A1'].number_format
        assert s['B1'].value==datetime(2024,11,27) and s['B1'].number_format=='dd/mm/yyyy'
        assert s['C1'].value=='=SUM(A1,1.5)' and a['Other']['A1'].value=='preserve'
        a.close()
        a=load_workbook(path,data_only=True);assert a['Data']['C1'].value==1236;a.close()
        old=xlrd.open_workbook(root/f'edited-{system}.xls',formatting_info=True)
        assert old.datemode==int(system=='1904')
        sh=old.sheet_by_index(0)
        assert sh.cell_value(0,0)==1234.5 and sh.cell_value(0,2)==1236
        assert sh.cell_value(0,1)==to_excel(datetime(2024,11,27),MAC_EPOCH if system=='1904' else WINDOWS_EPOCH)
        assert 'EUR' in old.format_map[old.xf_list[sh.cell_xf_index(0,0)].format_key].format_str
print('PASS M51 independent XLSX/XLS: explicit EUR, canonical formula, both date systems and source workbook preservation')
