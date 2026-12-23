# SPDX-License-Identifier: MIT
"""Independent XlsxWriter producer / openpyxl reader, not a Microsoft Excel run."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import subprocess
import xml.etree.ElementTree as ET
import xlsxwriter
from openpyxl import load_workbook

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
with TemporaryDirectory() as directory:
    root = Path(directory)
    for system in ['1900', '1904']:
        book = xlsxwriter.Workbook(root / f'independent-{system}.xlsx', {'date_1904': system == '1904'})
        sheet = book.add_worksheet('Arrays')
        bold = book.add_format({'bold': True})
        sheet.write_number('J1', 3)
        sheet.write_dynamic_array_formula('A1:B3', '=SEQUENCE(J1,2)', None, 1)
        for row, column, value in [(0, 1, 2), (1, 0, 3), (1, 1, 4), (2, 0, 5), (2, 1, 6)]:
            sheet.write_number(row, column, value, bold if value == 4 else None)
        sheet.write_dynamic_array_formula('D1:D2', '=FILTER(A1:A3,A1:A3>2)', None, 3)
        sheet.write_number('D2', 5)
        sheet.write_dynamic_array_formula('F1', '=LAMBDA(_xlpm.x,_xlpm.x*2)(3)', None, 6)
        sheet.write_dynamic_array_formula('F3', '=_xlfn.LET(_xlpm.x,2,_xlpm.x+1)', None, 3)
        sheet.write_dynamic_array_formula('H1', '=SUM(ANCHORARRAY(A1))', None, 21)
        book.close()
    subprocess.run(['node', '--import', 'tsx', 'tests/m32-array-interop.mjs', str(root)], check=True)
    for system in ['1900', '1904']:
        path = root / f'edited-{system}.xlsx'
        data = load_workbook(path, data_only=True).active
        assert [data[x].value for x in ['A1', 'B1', 'A2', 'B2']] == [1, 2, 3, 4]
        assert data['A3'].value is None and data['B3'].value is None
        assert [data[x].value for x in ['D1', 'D2', 'F1', 'F3', 'H1']] == [3, None, 6, 3, 10]
        formulas = load_workbook(path, data_only=False).active
        assert formulas['A1'].value.ref == 'A1:B2'
        assert formulas['A1'].value.text == '=_xlfn.SEQUENCE(J1,2)'
        assert formulas['D1'].value.text == '=_xlfn._xlws.FILTER(A1:A3,A1:A3>2)'
        assert formulas['H1'].value.ref == 'H1' and formulas['H1'].value.text == '=SUM(_xlfn.ANCHORARRAY(A1))'
        assert formulas['B2'].font.bold is True
        with ZipFile(root / f'independent-{system}.xlsx') as before, ZipFile(path) as after:
            assert before.read('xl/metadata.xml') == after.read('xl/metadata.xml')
            assert set(before.namelist()) == set(after.namelist())
            for name in before.namelist():
                if name not in ['xl/worksheets/sheet1.xml', 'xl/styles.xml']:
                    assert before.read(name) == after.read(name), name
    data = load_workbook(root / 'exported.xlsx', data_only=True).active
    assert [data[x].value for x in ['A1', 'B2', 'C2', 'E1', 'E2', 'G1', 'G3', 'J1', 'J3']] == [1, 5, 6, 3, 4, 6, 3, '#CALC!', '#SPILL!']
    assert data['J1'].data_type == 'e' and data['J3'].data_type == 'e'
    with ZipFile(root / 'exported.xlsx') as archive:
        sheet = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
        cells = {node.attrib['r']: node for node in sheet.findall('.//m:c', NS)}
        assert cells['A1'].attrib['cm'] == '1'
        assert cells['A1'].find('m:f', NS).attrib == {'t': 'array', 'ref': 'A1:C2'}
        assert cells['E1'].find('m:f', NS).text.startswith('_xlfn._xlws.FILTER(')
        assert '_xlpm.x' in cells['G1'].find('m:f', NS).text
        metadata = ET.fromstring(archive.read('xl/metadata.xml'))
        assert metadata.find('m:metadataTypes/m:metadataType', NS).attrib['name'] == 'XLDAPR'
print('PASS M32 independent dynamic-array metadata, cached values, scope prefixes, shrink, style and modern error interoperability')
