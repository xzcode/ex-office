# SPDX-License-Identifier: MIT
"""Independent XLSX authorship, edited calculation caches and BIFF8 readback.
Expected statistical values generated with SciPy 1.17.0; no SciPy dependency."""
from pathlib import Path
from tempfile import TemporaryDirectory
from math import isclose
from zipfile import ZipFile
import json, subprocess
import xlsxwriter
from openpyxl import load_workbook
import xlrd
from xlrd.formula import func_defs
cases=[
 ('=PERCENTRANK(D1:D9,5.43)',.351),
 ('=_xlfn.PERCENTRANK.INC(D1:D9,7)',.75),
 ('=_xlfn.PERCENTRANK.EXC(D1:D9,5.43)',.381),
 ('=PROB(E1:E4,F1:F4,2)',.2),
 ('=CHITEST(G1:H2,I1:J2)',.009823274507519235),
 ('=_xlfn.CHISQ.TEST(G1:H2,I1:J2)',.009823274507519235),
 ('=FTEST(A1:A5,B1:B5)',.6483178467861745),
 ('=_xlfn.F.TEST(B1:B5,A1:A5)',.6483178467861745),
 ('=TTEST(A1:A5,B1:B5,2,1)',.00024133958617302193),
 ('=_xlfn.T.TEST(A1:A5,B1:B5,2,3)',.002866267025450931),
 ('=ZTEST(C1:C10,4)',.09057419685136386),
 ('=_xlfn.Z.TEST(C1:C10,4)',.09057419685136386),
]
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    (root/'cases.json').write_text(json.dumps(cases),encoding='utf-8')
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            s=book.add_worksheet('Data')
            for i,v in enumerate([[6,7,9,15,21],[20,28,31,38,40],[3,6,7,8,6,5,4,2,1,9],[1,2,3,6,6,6,7,8,9],[0,1,2,3],[.2,.3,.1,.4],[10,20],[20,10],[15,15],[15,15]]):
                s.write_column(0,i,v)
            for i,(formula,_) in enumerate(cases):s.write_formula(i,19,formula,None,0)
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m52-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        original=root/f'source-{system}.xlsx';edited=root/f'edited-{system}.xlsx'
        a=load_workbook(original);b=load_workbook(edited);v=load_workbook(edited,data_only=True)
        for i,(formula,value) in enumerate(cases,1):
            assert a['Data'].cell(i,20).value==b['Data'].cell(i,20).value,formula
            assert isclose(v['Data'].cell(i,20).value,value,rel_tol=2e-9,abs_tol=1e-12),formula
        assert b['Other']['A1'].value=='preserve'
        a.close();b.close();v.close()
        with ZipFile(original) as a,ZipFile(edited) as b:
            assert set(a.namelist())==set(b.namelist())
            for name in a.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert a.read(name)==b.read(name),name
    old=xlrd.open_workbook(root/'legacy.xls').sheet_by_index(0)
    for i,(formula,value) in enumerate(json.loads((root/'legacy-cases.json').read_text())):
        assert isclose(old.cell_value(i,19),value,rel_tol=2e-9,abs_tol=1e-12),formula
    ids=json.loads((root/'ids.json').read_text())
    assert len(ids)==6
    for name,identifier in ids.items():assert func_defs[identifier][0]==name,(name,identifier)
print('PASS M52 independent XLSX both date systems, edited probability caches, original formula and source preservation, 6 BIFF8 IDs')
