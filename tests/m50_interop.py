# SPDX-License-Identifier: MIT
"""Independent XLSX authorship, formula and cache readback, BIFF8 Ftab admission."""
from pathlib import Path
from tempfile import TemporaryDirectory
from math import exp, log, pi, sqrt, isclose
from zipfile import ZipFile
import subprocess
import json
import xlsxwriter
from openpyxl import load_workbook
import xlrd
from xlrd.formula import func_defs

t=182/360
cases=[
 ('=BETADIST(A1,2,2)',.5),('=BETAINV(0.5,2,2)',.5),
 ('=_xlfn.BETA.DIST(0.5,2,2,FALSE)',1.5),('=_xlfn.BETA.INV(0.5,2,2,10,20)',15),
 ('=GAMMADIST(2,1,2,TRUE)',1-exp(-1)),('=GAMMAINV(0.5,1,2)',2*log(2)),
 ('=_xlfn.GAMMA.DIST(2,1,2,FALSE)',exp(-1)/2),('=_xlfn.GAMMA.INV(0.5,1,2)',2*log(2)),
 ('=CHIDIST(2,2)',exp(-1)),('=CHIINV(0.5,2)',2*log(2)),
 ('=_xlfn.CHISQ.DIST(2,2,TRUE)',1-exp(-1)),('=_xlfn.CHISQ.DIST.RT(2,2)',exp(-1)),
 ('=_xlfn.CHISQ.INV(0.5,2)',2*log(2)),('=_xlfn.CHISQ.INV.RT(0.5,2)',2*log(2)),
 ('=FDIST(1,2,2)',.5),('=FINV(0.5,2,2)',1),
 ('=_xlfn.F.DIST(1,2,2,FALSE)',.25),('=_xlfn.F.DIST.RT(1,2,2)',.5),
 ('=_xlfn.F.INV(0.5,2,2)',1),('=_xlfn.F.INV.RT(0.5,2,2)',1),
 ('=TDIST(1,1,2)',.5),('=TINV(0.5,1)',1),
 ('=_xlfn.T.DIST(1,1,FALSE)',1/(2*pi)),('=_xlfn.T.DIST.RT(1,1)',.25),
 ('=_xlfn.T.DIST.2T(1,1)',.5),('=_xlfn.T.INV(0.75,1)',1),
 ('=_xlfn.T.INV.2T(0.5,1)',1),('=_xlfn.CONFIDENCE.T(0.5,2,2)',sqrt(2)),
 ('=DISC(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',.05/t),
 ('=INTRATE(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',5/95/t),
 ('=RECEIVED(DATE(2024,1,1),DATE(2024,7,1),95,0.05,2)',95/(1-.05*t)),
 ('=PRICEDISC(DATE(2024,1,1),DATE(2024,7,1),0.05,100,2)',100*(1-.05*t)),
 ('=YIELDDISC(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',5/95/t),
 ('=TBILLPRICE(DATE(2024,1,1),DATE(2024,4,1),0.05)',100*(1-.05*91/360)),
 ('=TBILLYIELD(DATE(2024,1,1),DATE(2024,4,1),98)',2/98*360/91),
 ('=TBILLEQ(DATE(2024,1,1),DATE(2024,4,1),0.05)',365*.05/(360-.05*91)),
]
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    (root/'cases.json').write_text(json.dumps(cases),encoding='utf-8')
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            sheet=book.add_worksheet('Data');sheet.write('A1',.25)
            for i,(formula,_) in enumerate(cases):sheet.write_formula(i,2,formula,None,0)
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m50-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        original=root/f'source-{system}.xlsx';edited=root/f'edited-{system}.xlsx'
        with original.open('rb') as f,edited.open('rb') as g:
            a=load_workbook(f);b=load_workbook(g)
            for i,(formula,_) in enumerate(cases,1):assert a['Data'].cell(i,3).value==b['Data'].cell(i,3).value,formula
            assert b['Data']['A1'].value==.5 and b['Other']['A1'].value=='preserve'
            a.close();b.close()
        with edited.open('rb') as f:
            a=load_workbook(f,data_only=True)
            for i,(formula,value) in enumerate(cases,1):
                actual=a['Data'].cell(i,3).value
                assert isinstance(actual,(float,int)) and isclose(actual,value,rel_tol=2e-9,abs_tol=1e-12),(formula,actual,value)
            a.close()
        with ZipFile(original) as a,ZipFile(edited) as b:
            assert set(a.namelist())==set(b.namelist())
            for name in a.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert a.read(name)==b.read(name),name
    sheet=xlrd.open_workbook(root/'legacy.xls').sheet_by_index(0)
    for i,(formula,value) in enumerate(json.loads((root/'legacy-cases.json').read_text())):
        assert isclose(sheet.cell_value(i,2),value,rel_tol=2e-9,abs_tol=1e-12),formula
    ids=json.loads((root/'ids.json').read_text());assert len(ids)==10
    for name,identifier in ids.items():assert func_defs[identifier][0]==name,(name,identifier)
print('PASS M50 all 36 function names: independent XLSX two-date-system roundtrip, recalculated caches and 10 BIFF8 IDs')
