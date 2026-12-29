# SPDX-License-Identifier: MIT
"""Independent authored XLSX and readback; closed-form and published Excel
examples for regular coupons, yield, duration, interest and depreciation."""
from pathlib import Path
from tempfile import TemporaryDirectory
from math import isclose
from datetime import datetime
from zipfile import ZipFile
import json,subprocess
import xlsxwriter
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel,WINDOWS_EPOCH,MAC_EPOCH
import xlrd
from xlrd.formula import func_defs

def serial(y,m,d):
    return {s:to_excel(datetime(y,m,d),epoch) for s,epoch in [('1900',WINDOWS_EPOCH),('1904',MAC_EPOCH)]}
def price(y):
    return sum(2.875/(1+y/2)**(.5+k) for k in range(20))+100/(1+y/2)**19.5-1.4375
def duration():
    flows=[(i/2,(4+(100 if i==59 else 0))/(1+.09/2)**i) for i in range(1,60)]
    return sum(t*v for t,v in flows)/sum(v for t,v in flows)
schedule='DATE(2024,2,15),DATE(2026,11,15),2,0'
cases=[
 ('=COUPDAYBS('+schedule+')',90,90),
 ('=COUPDAYS('+schedule+')',180,180),
 ('=COUPDAYSNC('+schedule+')',90,90),
 ('=COUPNCD('+schedule+')',serial(2024,5,15),serial(2024,5,15)),
 ('=COUPPCD('+schedule+')',serial(2023,11,15),serial(2023,11,15)),
 ('=COUPNUM('+schedule+')',6,6),
 ('=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,A1,100,2,0)',price(.05),price(.065)),
 ('=YIELD(DATE(2008,2,15),DATE(2017,11,15),0.0575,E7,100,2,0)',.05,.065),
 ('=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)',duration(),duration()),
 ('=MDURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)',duration()/1.045,duration()/1.045),
 ('=ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)',100*75/365,100*75/365),
 ('=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)',99.98449887555694,99.98449887555694),
 ('=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)',0.060954333691538576,0.060954333691538576),
 ('=VDB(2400,300,120,6,18)',2400*((1-2/120)**6-(1-2/120)**18),2400*((1-2/120)**6-(1-2/120)**18)),
]
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    (root/'cases.json').write_text(json.dumps(cases),encoding='utf-8')
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            sheet=book.add_worksheet('Bonds');sheet.write('A1',.05)
            for i,(formula,value,_) in enumerate(cases):sheet.write_formula(i,4,formula,None,value[system] if isinstance(value,dict) else value)
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m52-finance-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        original=root/f'source-{system}.xlsx';edited=root/f'edited-{system}.xlsx'
        with original.open('rb') as f,edited.open('rb') as g:
            a=load_workbook(f);b=load_workbook(g)
            for i,(formula,_,_) in enumerate(cases,1):assert a['Bonds'].cell(i,5).value==b['Bonds'].cell(i,5).value,formula
            assert b['Other']['A1'].value=='preserve'
            a.close();b.close()
        with edited.open('rb') as f:
            a=load_workbook(f,data_only=True)
            for i,(formula,_,value) in enumerate(cases,1):
                expected=value[system] if isinstance(value,dict) else value
                actual=a['Bonds'].cell(i,5).value
                assert isclose(actual,expected,rel_tol=2e-9,abs_tol=1e-10),(formula,actual,expected)
            a.close()
        with ZipFile(original) as a,ZipFile(edited) as b:
            assert set(a.namelist())==set(b.namelist())
            for name in a.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert a.read(name)==b.read(name),name
    old=xlrd.open_workbook(root/'legacy.xls').sheet_by_index(0)
    assert isclose(old.cell_value(0,0),cases[-1][2],rel_tol=1e-10) and func_defs[222][0]=='VDB'
print('PASS M52c all 14 financial functions, independent XLSX two-date-system edits, original formula/cache preservation, and BIFF8 VDB')
