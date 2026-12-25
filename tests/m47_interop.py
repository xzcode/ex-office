# SPDX-License-Identifier: MIT
"""Independent native producer and readback. Numeric references come from
Python math/statistics and directly derived cashflow/database examples."""
from pathlib import Path
from tempfile import TemporaryDirectory
from math import erf, erfc, sqrt, pi, isclose, acosh, asinh, atanh
from statistics import NormalDist, variance, pvariance
from datetime import date
from zipfile import ZipFile
import json
import subprocess
import xlsxwriter
import xlrd
from xlrd.formula import func_defs
from openpyxl import load_workbook
normal=NormalDist()
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    cases=[
        ('=ACOSH(2)',acosh(2)),('=ASINH(1)',asinh(1)),('=ATANH(0.5)',atanh(.5)),
        ('=CEILING(-7,2)',-6),('=FLOOR(-7,-2)',-6),('=_xlfn.FLOOR.MATH(-7,2)',-8),
        ('=DB(1000,100,5,1)',369),('=DDB(1000,100,5,2)',240),
        ('=RATE(2,0,100,-121)',.1),('=MIRR(J1:J3,0.1,0.1)',.1),
        ('=XNPV(0.1,J1:J3,K1:K3)',0),('=XIRR(J1:J3,K1:K3)',.1),
        ('=_xlfn.RRI(2,100,121)',.1),('=_xlfn.PDURATION(0.1,100,121)',2),
        ('=GEOMEAN(L1:L3)',4),('=HARMEAN(M1:M3)',12/7),
        ('=MODE(N1:N4)',2),('=_xlfn.MODE.SNGL(N1:N4)',2),
        ('=NORMDIST(1.7,0,1,TRUE)',normal.cdf(1.7)),
        ('=NORMSINV(0.025)',normal.inv_cdf(.025)),
        ('=_xlfn.NORM.S.DIST(-3,TRUE)',normal.cdf(-3)),
        ('=_xlfn.NORM.S.INV(0.999)',normal.inv_cdf(.999)),
        ('=_xlfn.ERF.PRECISE(0.4)',erf(.4)),('=_xlfn.ERFC.PRECISE(3)',erfc(3)),
        ('=ERF(0.2,0.7)',erf(.7)-erf(.2)),('=ERFC(1)',erfc(1)),
        ('=CHAR(65)','A'),('=CODE("A")',65),('=PROPER("hello WORLD")','Hello World'),
        ('=_xlfn.UNICHAR(20013)','中'),('=_xlfn.UNICODE("中")',20013),
        ('=_xlfn.TEXTJOIN(",",FALSE,A6:A8)','a,,c'),
        ('=_xlfn.CONCAT(A6:A8)','ac'),
        ('=DAYS360(DATE(2024,1,1),DATE(2024,2,1))',30),
        ('=_xlfn.NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,7),11)',6),
        ('=_xlfn.WORKDAY.INTL(DATE(2024,1,5),1,11)',45297),
        ('=DSUM(A1:C5,"Amount",E1:F3)',90),('=DCOUNT(A1:C5,3,E1:F3)',3),
        ('=DCOUNTA(A1:C5,"Amount",E1:F3)',3),('=DAVERAGE(A1:C5,3,E1:F3)',30),
        ('=DMIN(A1:C5,3,E1:F3)',20),('=DMAX(A1:C5,3,E1:F3)',40),
        ('=DPRODUCT(A1:C5,3,E1:F3)',24000),('=DGET(A1:C5,3,H1:H2)',20),
        ('=DSTDEV(A1:C5,3,E1:F3)',sqrt(variance([20,30,40]))),
        ('=DSTDEVP(A1:C5,3,E1:F3)',sqrt(pvariance([20,30,40]))),
        ('=DVAR(A1:C5,3,E1:F3)',variance([20,30,40])),
        ('=DVARP(A1:C5,3,E1:F3)',pvariance([20,30,40])),
        ('=DSUM(A1:C5,3,P1:P2)',85), # 15+30+40 after the changed East amount
    ]
    (root/'cases.json').write_text(json.dumps(cases,ensure_ascii=False))
    for system in ['1900','1904']:
        offset=1462 if system=='1904' else 0
        w=xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'})
        s=w.add_worksheet('Data')
        for i,row in enumerate([['Region','Product','Amount'],['East','A',10],['West','A',20],['East','B',30],['East','C',40]]):s.write_row(i,0,row)
        s.write_row('E1',['Region','Amount']);s.write_row('E2',['East','>=30']);s.write('E3','West')
        s.write_column('H1',['Region','West']);s.write('A6','a');s.write('A8','c')
        s.write_column('J1',[-100,0,121]);s.write_column('K1',[44197-offset,44562-offset,44927-offset])
        s.write_column('L1',[1,4,16]);s.write_column('M1',[1,2,4]);s.write_column('N1',[1,2,2,3]);s.write_column('P1',['Region','East'])
        for i,(f,_) in enumerate(cases):s.write_formula(i,19,f,None,0)
        w.close()
    subprocess.run(['node','--import','tsx','tests/m47-interop.mjs',str(root)],check=True)
    def verify(actual,expected,where):
        if isinstance(expected,str):assert actual==expected,(where,actual,expected)
        else:assert isinstance(actual,(float,int)) and isclose(actual,expected,rel_tol=1e-9,abs_tol=1e-9),(where,actual,expected)
    for system in ['1900','1904']:
        source=root/f'source-{system}.xlsx';edited=root/f'edited-{system}.xlsx'
        a=load_workbook(source).active;b=load_workbook(edited).active;v=load_workbook(edited,data_only=True).active
        for i,(formula,expected) in enumerate(cases,1):
            assert a.cell(i,20).value==b.cell(i,20).value,formula
            if 'WORKDAY.INTL' in formula and system=='1904':expected-=1462
            verify(v.cell(i,20).value,expected,formula)
        assert b['C2'].value==15
        with ZipFile(source) as a,ZipFile(edited) as b:
            assert set(a.namelist())==set(b.namelist())
            for name in a.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert a.read(name)==b.read(name),name
    old=xlrd.open_workbook(root/'legacy.xls').sheet_by_index(0)
    for i,(formula,expected) in enumerate(json.loads((root/'legacy-formulas.json').read_text())):
        if formula=='=DSUM(A1:C5,3,P1:P2)':expected=80
        verify(old.cell_value(i,19),expected,formula)
    ids=json.loads((root/'biff8-ids.json').read_text());assert len(ids)==39
    for name,identifier in ids.items():assert func_defs[identifier][0]==name,(name,identifier)
print('PASS M47 independent XLSX producer, two date systems, math/statistics references, source preservation and 39 BIFF8 function IDs')
