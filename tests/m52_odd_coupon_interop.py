# SPDX-License-Identifier: MIT
"""Independently authored XLSX formulas and cash-flow/calendar cache oracles."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from math import isclose
from datetime import date
import json,subprocess
import xlsxwriter
from openpyxl import load_workbook
first='DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1)'
last='DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15)'
amor='2400,DATE(2008,8,19),DATE(2008,12,31),300'
def first_price(y):
    issue=date(2008,10,15);settle=date(2008,11,11);fc=date(2009,3,1);prev=date(2008,9,1)
    E=(fc-prev).days;remaining=(fc-settle).days/E;first_fraction=(fc-issue).days/E
    C=100*.0785/2
    return C*first_fraction/(1+y/2)**remaining+sum((C+(100 if i==24 else 0))/(1+y/2)**(remaining+i) for i in range(1,25))-C*(settle-issue).days/E
def last_price(y):
    return (100+1.875*240/180)/(1+y/2*128/180)-1.875*112/180
cases=[
 ('=ACCRINT(DATE(2008,3,1),DATE(2008,9,1),DATE(2008,5,1),0.1,1000,2,0)',50*60/180,50*60/180),
 ('=AMORLINC('+amor+',1,0.15,1)',360,360),
 ('=AMORDEGRC('+amor+',1,0.15,1)',776,776),
 ('=ODDFPRICE('+first+',0.0785,A1,100,2,1)',first_price(.05),first_price(.0625)),
 ('=ODDFYIELD('+first+',0.0785,C4,100,2,1)',.05,.0625),
 ('=ODDLPRICE('+last+',0.0375,A1,100,2,0)',last_price(.05),last_price(.0625)),
 ('=ODDLYIELD('+last+',0.0375,C6,100,2,0)',.05,.0625),
 ('=ACCRINT(DATE(2024,1,15),DATE(2024,7,15),DATE(2025,4,15),0.1,1000,2,0,FALSE)',75,75),
]
with TemporaryDirectory() as tmp:
    root=Path(tmp);(root/'cases.json').write_text(json.dumps(cases),encoding='utf-8')
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            s=book.add_worksheet('Bonds');s.write('A1',.05);s.write('A2',5)
            for i,(formula,value,_) in enumerate(cases):s.write_formula(i,2,formula,None,value)
            s.write_dynamic_array_formula('C9','=_xlfn.LAMBDA(_xlpm.x,_xlpm.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(A2,)',None,5)
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m52-odd-coupon-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        src=root/f'source-{system}.xlsx';dst=root/f'edited-{system}.xlsx'
        a=load_workbook(src);b=load_workbook(dst);v=load_workbook(dst,data_only=True)
        for i,(formula,_,expected) in enumerate(cases,1):
            assert a['Bonds'].cell(i,3).value==b['Bonds'].cell(i,3).value,formula
            assert isclose(v['Bonds'].cell(i,3).value,expected,rel_tol=3e-9,abs_tol=1e-10),(formula,v['Bonds'].cell(i,3).value,expected)
        assert b['Bonds']['C9'].value.text==a['Bonds']['C9'].value.text
        assert v['Bonds']['C9'].value==7 and b['Other']['A1'].value=='preserve'
        a.close();b.close();v.close()
        with ZipFile(src) as before,ZipFile(dst) as after:
            assert set(before.namelist())==set(after.namelist())
            for name in before.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert before.read(name)==after.read(name),name
print('PASS M52g independent odd coupon, depreciation, LAMBDA omission formulas and edited native caches in both date systems')
