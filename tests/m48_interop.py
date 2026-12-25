# SPDX-License-Identifier: MIT
"""Independent XLSX authorship; Python math/statistics and native readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from math import comb, factorial, exp, log, gamma, lgamma, sqrt, pi, isclose, atanh, tanh
from statistics import NormalDist, variance, pvariance
from zipfile import ZipFile
import json
import subprocess
import xlsxwriter
import xlrd
from xlrd.formula import func_defs
from openpyxl import load_workbook
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    cases=[
      ('=ROW(A5)',5),('=COLUMN(C1)',3),('=ROWS(A1:B5)',5),('=COLUMNS(A1:B5)',2),('=AREAS(A1:B5)',1),
      ('=ISREF(A1)',True),('=_xlfn.ISFORMULA(H1)',False),('=_xlfn.SHEET()',1),('=_xlfn.SHEETS()',2),
      ('=ADDRESS(2,3,4,FALSE,"Other Sheet")',"'Other Sheet'!R[2]C[3]"),
      ('=DATEVALUE("2024-01-01")',45292),('=TIMEVALUE("12:30:00")',12.5/24),
      ('=DATEDIF(DATE(2020,1,1),DATE(2024,1,1),"Y")',4),('=YEARFRAC(DATE(2024,1,1),DATE(2025,1,1),3)',366/365),
      ('=VALUE("12.5")',12.5),('=_xlfn.NUMBERVALUE("2.500,27",",",".")',2500.27),
      ('=FIXED(1234.567,2)','1,234.57'),('=TEXT(12.5,"0.00")','12.50'),
      ('=_xlfn.TEXTBEFORE("A-B-C","-",2)','A-B'),('=_xlfn.TEXTAFTER("A-B-C","-",-1)','C'),
      ('=PERMUT(5,2)',20),('=ROMAN(1999)','MCMXCIX'),('=_xlfn.ARABIC("MCMXCIX")',1999),
      ('=SERIESSUM(2,0,1,I1:I3)',17),
      ('=SUMX2MY2(A1:A5,B1:B5)',sum(x*x-y*y for x,y in zip([6,2,3,4,5],[2,4,6,8,10]))),
      ('=SUMX2PY2(A1:A5,B1:B5)',sum(x*x+y*y for x,y in zip([6,2,3,4,5],[2,4,6,8,10]))),
      ('=SUMXMY2(A1:A5,B1:B5)',sum((x-y)**2 for x,y in zip([6,2,3,4,5],[2,4,6,8,10]))),
      ('=AVERAGEA(C1:C5)',1.5),('=MAXA(C1:C5)',5),('=MINA(C1:C5)',0),
      ('=VARA(C1:C5)',variance([5,1,0,0])),('=VARPA(C1:C5)',pvariance([5,1,0,0])),
      ('=STDEVA(C1:C5)',sqrt(variance([5,1,0,0]))),('=STDEVPA(C1:C5)',sqrt(pvariance([5,1,0,0]))),
      ('=TRIMMEAN(I1:I5,0.4)',3),('=STEYX(I1:I5,J1:J5)',0),
      ('=FISHER(0.5)',atanh(.5)),('=FISHERINV(0.5)',tanh(.5)),
      ('=BINOMDIST(2,4,0.5,FALSE)',comb(4,2)*.5**4),
      ('=_xlfn.BINOM.DIST(2,4,0.5,TRUE)',sum(comb(4,k)*.5**4 for k in range(3))),
      ('=CRITBINOM(10,0.5,0.5)',5),('=_xlfn.BINOM.INV(10,0.5,0.5)',5),
      ('=POISSON(3,2,FALSE)',exp(-2)*2**3/factorial(3)),('=_xlfn.POISSON.DIST(3,2,TRUE)',sum(exp(-2)*2**k/factorial(k) for k in range(4))),
      ('=EXPONDIST(2,0.5,TRUE)',1-exp(-1)),('=_xlfn.EXPON.DIST(2,0.5,FALSE)',.5*exp(-1)),
      ('=WEIBULL(2,2,3,TRUE)',1-exp(-4/9)),('=_xlfn.WEIBULL.DIST(2,2,3,FALSE)',4/9*exp(-4/9)),
      ('=LOGNORMDIST(1,0,1)',.5),('=_xlfn.LOGNORM.DIST(1,0,1,FALSE)',1/sqrt(2*pi)),
      ('=LOGINV(0.5,0,1)',1),('=_xlfn.LOGNORM.INV(0.5,0,1)',1),
      ('=CONFIDENCE(0.05,2,100)',NormalDist().inv_cdf(.975)*.2),('=_xlfn.CONFIDENCE.NORM(0.05,2,100)',NormalDist().inv_cdf(.975)*.2),
      ('=GAMMALN(5)',lgamma(5)),('=_xlfn.GAMMA(5)',gamma(5)),
      ('=NEGBINOMDIST(2,3,0.5)',comb(4,2)*.5**5),('=_xlfn.NEGBINOM.DIST(2,3,0.5,TRUE)',sum(comb(k+2,k)*.5**(k+3) for k in range(3))),
      ('=HYPGEOMDIST(1,2,3,5)',comb(3,1)*comb(2,1)/comb(5,2)),('=_xlfn.HYPGEOM.DIST(1,2,3,5,TRUE)',.7),
      ('=CONVERT(1,"km","m")',1000),('=CONVERT(32,"F","C")',0),('=CONVERT(1,"Mibyte","byte")',2**20),
      ('=COMPLEX(3,4)','3+4i'),('=IMREAL("3+4i")',3),('=IMABS("3+4i")',abs(3+4j)),
      ('=IMDIV("4+2i","2")','2+i'),('=IMSQRT("-4")','2i'),('=IMPOWER("1+i",2)','2i'),
      ('=IMSUM("1+i","2+3i")','3+4i'),('=IMPRODUCT("1+i","1-i")','2'),
      ('=DOLLARDE(1.02,16)',1.125),('=DOLLARFR(1.125,16)',1.02),
      ('=CUMIPMT(0.1,2,100,1,2,0)',-15.23809523809524),('=CUMPRINC(0.1,2,100,1,2,0)',-100),
    ]
    (root/'cases.json').write_text(json.dumps(cases,ensure_ascii=False))
    for system in ['1900','1904']:
        w=xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'})
        s=w.add_worksheet('Data');w.add_worksheet('Other Sheet')
        s.write_column('A1',[1,2,3,4,5]);s.write_column('B1',[2,4,6,8,10]);s.write_column('C1',[5,True,'text',False])
        s.write_formula('H1','=1+1',None,2);s.write_column('I1',[1,2,3,4,5]);s.write_column('J1',[2,4,6,8,10])
        for i,(f,_) in enumerate(cases):s.write_formula(i,19,f,None,0)
        w.close()
    subprocess.run(['node','--import','tsx','tests/m48-interop.mjs',str(root)],check=True)
    def verify(v,e,where):
        if isinstance(e,str):assert v==e,(where,v,e)
        elif isinstance(e,bool):assert v==e,(where,v,e)
        else:assert isinstance(v,(float,int)) and isclose(v,e,rel_tol=1e-9,abs_tol=1e-9),(where,v,e)
    for system in ['1900','1904']:
        original=root/f'source-{system}.xlsx';edited=root/f'edited-{system}.xlsx'
        a=load_workbook(original).active;b=load_workbook(edited).active;v=load_workbook(edited,data_only=True).active
        for i,(f,e) in enumerate(cases,1):
            assert a.cell(i,20).value==b.cell(i,20).value,f
            if system=='1904' and f.startswith('=DATEVALUE'):e-=1462
            verify(v.cell(i,20).value,e,f)
        with ZipFile(original) as a,ZipFile(edited) as b:
            assert set(a.namelist())==set(b.namelist())
            for name in a.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:assert a.read(name)==b.read(name),name
    old=xlrd.open_workbook(root/'legacy.xls').sheet_by_index(0)
    for i,(f,e) in enumerate(json.loads((root/'legacy-cases.json').read_text())):
        if f.startswith('=SUMX2MY2'):e=-165
        if f.startswith('=SUMX2PY2'):e=275
        if f.startswith('=SUMXMY2'):e=55
        verify(old.cell_value(i,19),e,f)
    ids=json.loads((root/'ids.json').read_text());assert len(ids)==41
    for name,identifier in ids.items():assert func_defs[identifier][0]==name,(name,identifier)
print('PASS M48 independent XLSX both date systems, reference metadata, text/numerical/complex results, source preservation and 41 BIFF8 IDs')
